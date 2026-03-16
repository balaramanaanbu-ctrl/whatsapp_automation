/**
 * Final Print Service WhatsApp Bot
 * Built with @whiskeysockets/baileys
 *
 * Features:
 *  - Multi-file upload queue
 *  - Wizard (custom page/colour selection)
 *  - Razorpay payment link + polling
 *  - SQLite order persistence
 *  - Startup payment recovery
 *  - Printing-ready notification
 *  - Refund flow (!refund <seq>)
 *  - !recover command
 *  - Office → PDF via bundled convert.py (MS Office COM)
 */

"use strict";

const {
    makeWASocket,
    useMultiFileAuthState,
    downloadMediaMessage,
    DisconnectReason,
    fetchLatestBaileysVersion,
} = require("@whiskeysockets/baileys");
const { sendButtons } = require("@ryuu-reinzz/button-helper");
const pino = require("pino");
const fs = require("fs");
const path = require("path");
const { v4: uuidv4 } = require("uuid");
const axios = require("axios");
const { DatabaseSync } = require("node:sqlite");
const { PDFDocument } = require("pdf-lib");
const util = require("util");
const { exec } = require("child_process");
const execAsync = util.promisify(exec);
const qrcode = require("qrcode-terminal");
const { Boom } = require("@hapi/boom");

// ─────────────────────────────────────────────
// CONFIGURATION
// ─────────────────────────────────────────────
const RAZORPAY_PROXY_API = process.env.RAZORPAY_PROXY_API || "https://print-backend-rho.vercel.app/api";
const PRICE_COLOR = parseFloat(process.env.PRICE_COLOR || "5.0");
const PRICE_BW_LOW = parseFloat(process.env.PRICE_BW_LOW || "2.0");
const PRICE_BW_BULK = parseFloat(process.env.PRICE_BW_BULK || "1.5");
const SURCHARGE_RATE = parseFloat(process.env.SURCHARGE_RATE || "0.10");
const URGENT_FEE = parseFloat(process.env.URGENT_FEE || "5.0");
const POLL_INTERVAL_MS = 10_000;   // 10 seconds
const POLL_TIMEOUT_MS = 600_000;  // 10 minutes
const NOTIFY_CHECK_MS = 20_000;   // 20 seconds

const DATA_DIR = path.join(__dirname, "orders");
if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR);

// ─────────────────────────────────────────────
// DATABASE
// ─────────────────────────────────────────────
const db = new DatabaseSync(path.join(__dirname, "printshop.db"));
db.exec("PRAGMA journal_mode = WAL;");

db.exec(`
  CREATE TABLE IF NOT EXISTS orders (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    seq_no           TEXT,
    created_at       TEXT,
    user_id          TEXT,
    chat_id          TEXT,
    username         TEXT,
    filename         TEXT,
    file_path        TEXT,
    color_bw         TEXT,
    pages            TEXT,
    total_pages      INTEGER,
    back_to_back     INTEGER DEFAULT 0,
    urgent           INTEGER DEFAULT 0,
    amount           REAL,
    payment_link_id  TEXT,
    payment_id       TEXT,
    payment_status   TEXT,
    printing_status  TEXT,
    notified_printed INTEGER DEFAULT 0
  );
  CREATE TABLE IF NOT EXISTS seq_counter (
    id       INTEGER PRIMARY KEY CHECK(id=1),
    last_seq INTEGER
  );
  INSERT OR IGNORE INTO seq_counter (id, last_seq) VALUES (1, 0);
  CREATE TABLE IF NOT EXISTS payment_intents (
    payment_link_id TEXT PRIMARY KEY,
    chat_id         TEXT,
    user_id         TEXT,
    username        TEXT,
    amount          REAL,
    payload_json    TEXT,
    status          TEXT,
    created_at      TEXT
  );
`);

// Prepared statements (node:sqlite uses positional ? params; named params need explicit { named: true })
const stmts = {
    getSeq: db.prepare("SELECT last_seq FROM seq_counter WHERE id=1"),
    updateSeq: db.prepare("UPDATE seq_counter SET last_seq=? WHERE id=1"),
    insertOrder: db.prepare(`
    INSERT INTO orders
      (seq_no, created_at, user_id, chat_id, username, filename, file_path,
       color_bw, pages, total_pages, back_to_back, urgent, amount,
       payment_link_id, payment_id, payment_status, printing_status, notified_printed)
    VALUES
      (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `),
    upsertIntent: db.prepare(`
    INSERT INTO payment_intents
      (payment_link_id, chat_id, user_id, username, amount, payload_json, status, created_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(payment_link_id) DO UPDATE SET status = excluded.status
  `),
    getIntentsByStatus: db.prepare("SELECT * FROM payment_intents WHERE status IN (SELECT value FROM json_each(?))"),
    setIntentStatus: db.prepare("UPDATE payment_intents SET status=? WHERE payment_link_id=?"),
    deleteIntent: db.prepare("DELETE FROM payment_intents WHERE payment_link_id=?"),
    getOrderById: db.prepare("SELECT * FROM orders WHERE id=?"),
    getOrdersByPL: db.prepare("SELECT seq_no FROM orders WHERE payment_link_id=? AND filename=? LIMIT 1"),
    pendingOrders: db.prepare("SELECT * FROM orders WHERE chat_id=? AND payment_status='PAID' AND printing_status='pending'"),
    printedUnnotified: db.prepare("SELECT payment_link_id, chat_id, MIN(seq_no) as seq_no FROM orders WHERE printing_status='printed' AND notified_printed=0 GROUP BY payment_link_id"),
    markNotified: db.prepare("UPDATE orders SET notified_printed=1 WHERE payment_link_id=?"),
    deleteOrder: db.prepare("DELETE FROM orders WHERE id=?"),
};

function nextSeqNumber() {
    const row = stmts.getSeq.get();
    const newSeq = ((row ? row.last_seq : 0)) + 1;
    stmts.updateSeq.run(newSeq);
    return String(newSeq);
}

function nowIso() {
    return new Date().toISOString();
}

// ─────────────────────────────────────────────
// SESSION MANAGEMENT
// ─────────────────────────────────────────────
const SESSIONS = new Map();

function getSession(jid) {
    if (!SESSIONS.has(jid)) {
        SESSIONS.set(jid, { files: [], awaiting: null, currentIndex: 0, downloadingCount: 0 });
    }
    return SESSIONS.get(jid);
}

// ─────────────────────────────────────────────
// HELPERS
// ─────────────────────────────────────────────
function priceBreakup(cPages, bPages, urgent, copies) {
    const costC = cPages * PRICE_COLOR;
    const rateBw = bPages > 10 ? PRICE_BW_BULK : PRICE_BW_LOW;
    const costB = bPages * rateBw;
    const base = costC + costB + (urgent ? URGENT_FEE : 0);
    return parseFloat((base * copies * (1.0 + SURCHARGE_RATE)).toFixed(2));
}

function parseSimpleRange(text, totalPages) {
    text = (text || "").toLowerCase().replace(/\s+/g, "");
    if (text === "all") return new Set([...Array(totalPages).keys()].map(i => i + 1));
    if (text === "none") return new Set();
    const result = new Set();
    for (const part of text.split(",")) {
        if (part.includes("-")) {
            const [a, b] = part.split("-").map(Number);
            if (!isNaN(a) && !isNaN(b)) {
                for (let i = Math.min(a, b); i <= Math.max(a, b); i++) {
                    if (i >= 1 && i <= totalPages) result.add(i);
                }
            }
        } else {
            const n = Number(part);
            if (!isNaN(n) && n >= 1 && n <= totalPages) result.add(n);
        }
    }
    return result;
}

async function getPdfPageCount(filePath) {
    try {
        const data = fs.readFileSync(filePath);
        const doc = await PDFDocument.load(data, { ignoreEncryption: true });
        return doc.getPageCount();
    } catch {
        return null;
    }
}

async function convertToPdf(inputPath) {
    const outputPath = inputPath.replace(/\.[^.]+$/, ".pdf");
    try {
        await execAsync(`python "${path.join(__dirname, "convert.py")}" "${inputPath}" "${outputPath}"`, {
            timeout: 60_000
        });
        if (fs.existsSync(outputPath)) return outputPath;
        return null;
    } catch (e) {
        console.error("[CONVERT]", e.message);
        return null;
    }
}

// ─────────────────────────────────────────────
// RAZORPAY API
// ─────────────────────────────────────────────
async function rzpCreateOrder(amount) {
    const res = await axios.post(`${RAZORPAY_PROXY_API}/create-order`, { amount: parseFloat(amount), currency: "INR" }, { timeout: 20_000 });
    return { id: res.data.id, short_url: res.data.short_url };
}

async function rzpGetStatus(paymentLinkId) {
    const res = await axios.get(`${RAZORPAY_PROXY_API}/order-status?paymentLinkId=${paymentLinkId}`, { timeout: 15_000 });
    return res.data;
}

async function rzpRefund(paymentId, amount) {
    const res = await axios.post(`${RAZORPAY_PROXY_API}/refund`, { payment_id: paymentId, refund_amount: parseFloat(amount) }, { timeout: 30_000 });
    return { id: res.data.id || "", status: res.data.status || "pending" };
}

// ─────────────────────────────────────────────
// ORDER CREATION (on payment success)
// ─────────────────────────────────────────────
function createRowsFromIntent(intent, userId, chatId, username, plId, payId) {
    // Idempotency: skip if already inserted for this payment + filename
    const existing = stmts.getOrdersByPL.get(plId, intent.filename);
    if (existing) return existing.seq_no;

    const label = intent.colorPages > 0 && intent.bwPages === 0 ? "color"
        : intent.bwPages > 0 && intent.colorPages === 0 ? "bw"
            : "mixed";

    const singlePrice = priceBreakup(intent.colorPages || 0, intent.bwPages || 0, intent.urgent, 1);
    const created = nowIso();
    let firstSeq = null;

    for (let c = 0; c < (intent.copies || 1); c++) {
        const seq = nextSeqNumber();
        if (!firstSeq) firstSeq = seq;
        // positional params: match column order in INSERT statement
        stmts.insertOrder.run(
            seq, created, String(userId),
            String(chatId), username || "",
            intent.filename, path.resolve(intent.filePath || ""),
            label, intent.spec || "",
            intent.totalPages || 0,
            intent.backToBack ? 1 : 0,
            intent.urgent ? 1 : 0,
            singlePrice,
            plId, payId,
            "PAID", "pending",
            0
        );
    }
    return firstSeq;
}

// ─────────────────────────────────────────────
// UI HELPERS — sendButtons wrapper
// ─────────────────────────────────────────────
/**
 * Send a button message. Falls back to plain text if sendButtons throws
 * (e.g. in group chats where interactive messages may be unsupported).
 */
async function btn(sock, jid, text, buttons, footer = "🖨️ Print Service") {
    try {
        await sendButtons(sock, jid, { text, footer, buttons });
    } catch (e) {
        // Graceful fallback: numbered plain-text menu
        console.warn("[BTN_FALLBACK]", e.message);
        const lines = buttons.map((b, i) => `  *${i + 1}.* ${b.text}`);
        await sock.sendMessage(jid, { text: `${text}\n\n${lines.join("\n")}\n\n_Reply with the number of your choice._` });
    }
}

// ─────────────────────────────────────────────
// BOT FLOW
// ─────────────────────────────────────────────
async function startNextConfig(sock, jid, session) {
    const idx = session.files.findIndex(f => f.spec === null);

    if (idx !== -1) {
        session.currentIndex = idx;
        const intent = session.files[idx];
        session.awaiting = "spec";

        const name = intent.filename.length > 28
            ? intent.filename.slice(0, 22) + "…" + intent.filename.slice(-4)
            : intent.filename;

        await btn(sock, jid,
            `📄 *${name}* — ${intent.totalPages} page${intent.totalPages !== 1 ? 's' : ''}\nSelect print type:`,
            [
                { id: "1", text: "B/W" },
                { id: "2", text: "Color" },
                { id: "3", text: "1st page color" },
                { id: "4", text: "Custom" },
            ],
            "Print type"
        );
    } else {
        await showBatchSummaryAndConfirm(sock, jid, session);
    }
}

async function showBatchSummaryAndConfirm(sock, jid, session) {
    let grandTotal = 0;
    const lines = [];
    for (const f of session.files) {
        if (!f.spec) continue;
        const price = priceBreakup(f.colorPages || 0, f.bwPages || 0, f.urgent, f.copies);
        grandTotal += price;
        lines.push(`• ${f.filename} x${f.copies} = ₹${price}`);
    }
    session.awaiting = "confirm_pay";
    await btn(sock, jid,
        `*Order Summary*\n${lines.join("\n")}\n\n*Total: ₹${grandTotal.toFixed(2)}*`,
        [
            { id: "pay",    text: "Pay Now" },
            { id: "cancel", text: "Cancel" },
        ],
        `₹${grandTotal.toFixed(2)}`
    );
}

async function processInput(sock, jid, session, text, userInfo) {
    const intent = session.files[session.currentIndex];
    const t = text.trim().toLowerCase();

    // ── Wizard Step 1 ──────────────────────────────────────────
    if (session.awaiting === "wizard_step1") {
        const selected = parseSimpleRange(text, intent.totalPages || 0);
        if (selected.size === 0) {
            return sock.sendMessage(jid, { text: "Invalid. Type *all* or a range like *1-5*." });
        }
        intent._wizardSelected = [...selected];
        session.awaiting = "wizard_step2";
        return sock.sendMessage(jid, { text: `${selected.size} pages selected.\nWhich pages in *color*? (Type *none*, *all*, or page numbers like *1,3*)` });
    }

    // ── Wizard Step 2 ──────────────────────────────────────────
    if (session.awaiting === "wizard_step2") {
        const selected = new Set(intent._wizardSelected || []);
        const colorReq = parseSimpleRange(text, intent.totalPages || 0);
        const finalColor = new Set([...selected].filter(p => colorReq.has(p)));
        const finalBw = new Set([...selected].filter(p => !finalColor.has(p)));
        intent.colorPages = finalColor.size;
        intent.bwPages = finalBw.size;
        intent.spec = "custom_wizard";
        delete intent._wizardSelected;

        // Proceed to b2b / copies
        return askBackToBack(sock, jid, session, intent);
    }

    // ── Spec menu ──────────────────────────────────────────────
    if (session.awaiting === "spec") {
        if (t === "1") {
            intent.colorPages = 0; intent.bwPages = intent.totalPages; intent.spec = "all-b";
        } else if (t === "2") {
            intent.colorPages = intent.totalPages; intent.bwPages = 0; intent.spec = "all-c";
        } else if (t === "3") {
            intent.colorPages = 1; intent.bwPages = Math.max(0, intent.totalPages - 1); intent.spec = "cover-color";
        } else if (t === "4") {
            session.awaiting = "wizard_step1";
            return sock.sendMessage(jid, { text: "Which pages to print? (Type *all* or *1-5* or *1,3,5*)" });
        } else {
            return sock.sendMessage(jid, { text: "Tap a button or reply 1–4." });
        }
        return askBackToBack(sock, jid, session, intent);
    }

    // ── Back-to-back ───────────────────────────────────────────
    if (session.awaiting === "b2b") {
        if (t === "yes" || t === "1") {
            intent.backToBack = true;
        } else if (t === "no" || t === "2") {
            intent.backToBack = false;
        } else {
            return sock.sendMessage(jid, { text: "Tap Yes or No." });
        }
        session.awaiting = "copies";
        return sock.sendMessage(jid, { text: "How many copies?" });
    }

    // ── Copies ─────────────────────────────────────────────────
    if (session.awaiting === "copies") {
        const copies = parseInt(t, 10);
        if (isNaN(copies) || copies < 1) {
            return sock.sendMessage(jid, { text: "Enter a number." });
        }
        intent.copies = copies;
        return startNextConfig(sock, jid, session);
    }

    // ── Confirm / Pay ──────────────────────────────────────────
    if (session.awaiting === "confirm_pay") {
        if (t === "pay")    return createBatchPaymentAndPoll(sock, jid, session, userInfo);
        if (t === "cancel") { SESSIONS.delete(jid); return sock.sendMessage(jid, { text: "Cancelled." }); }
        return sock.sendMessage(jid, { text: "Tap Pay or Cancel." });
    }
}

async function askBackToBack(sock, jid, session, intent) {
    if ((intent.totalPages || 0) > 1) {
        session.awaiting = "b2b";
        return btn(sock, jid,
            "Back-to-back printing?",
            [
                { id: "yes", text: "Yes" },
                { id: "no",  text: "No"  },
            ],
            "Saves paper"
        );
    } else {
        intent.backToBack = false;
        session.awaiting = "copies";
        return sock.sendMessage(jid, { text: "How many copies?" });
    }
}

// ─────────────────────────────────────────────
// PAYMENT & POLLING
// ─────────────────────────────────────────────
async function createBatchPaymentAndPoll(sock, jid, session, userInfo) {
    await sock.sendMessage(jid, { text: "Generating payment link..." });

    let grandTotal = 0;
    const configuredFiles = session.files.filter(f => f.spec);
    for (const f of configuredFiles) {
        grandTotal += priceBreakup(f.colorPages || 0, f.bwPages || 0, f.urgent, f.copies);
    }
    grandTotal = parseFloat(grandTotal.toFixed(2));

    if (grandTotal < 1) {
        return sock.sendMessage(jid, { text: "Total amount too low." });
    }

    let pid, link;
    try {
        ({ id: pid, short_url: link } = await rzpCreateOrder(grandTotal));
    } catch (e) {
        console.error("[PAYMENT]", e.message);
        return sock.sendMessage(jid, { text: "Error generating payment link. Please try again." });
    }

    // Persist intent so we can recover after restart
    const payload = JSON.stringify({ files: configuredFiles });
    stmts.upsertIntent.run(
        pid, jid, userInfo.id,
        userInfo.username || "", grandTotal,
        payload, "ACTIVE", nowIso()
    );

    await sock.sendMessage(jid, {
        text: `*Pay ₹${grandTotal}*\n${link}\n_(Link expires in 10 min)_`,
    });

    // Poll for payment
    const deadline = Date.now() + POLL_TIMEOUT_MS;
    const pollHandle = setInterval(async () => {
        try {
            if (Date.now() > deadline) {
                clearInterval(pollHandle);
                stmts.setIntentStatus.run("EXPIRED", pid);
                await sock.sendMessage(jid, { text: "Payment link expired. Type !recover to retry." });
                return;
            }
            const statusData = await rzpGetStatus(pid);
            if (statusData.status === "paid") {
                clearInterval(pollHandle);
                const payId = (statusData.payments?.[0]?.payment_id) || "unknown";
                let firstSeq = null;
                for (const f of configuredFiles) {
                    const seq = createRowsFromIntent(f, userInfo.id, jid, userInfo.username, pid, payId);
                    if (!firstSeq) firstSeq = seq;
                }
                stmts.deleteIntent.run(pid);
                SESSIONS.delete(jid);
                await sock.sendMessage(jid, { text: `Payment received! Order #${firstSeq} sent to printer.` });
            } else if (statusData.status === "expired" || statusData.status === "cancelled") {
                clearInterval(pollHandle);
                stmts.setIntentStatus.run(statusData.status.toUpperCase(), pid);
                await sock.sendMessage(jid, { text: `Payment ${statusData.status}. Type !recover to retry.` });
            }
        } catch (e) {
            // Ignore transient network errors during polling
        }
    }, POLL_INTERVAL_MS);
}

// ─────────────────────────────────────────────
// PERIODIC JOBS
// ─────────────────────────────────────────────
function startPeriodicJobs(sock) {
    // Notify users when their order is marked "printed" by the shop
    setInterval(async () => {
        const batches = stmts.printedUnnotified.all();
        for (const b of batches) {
            try {
                await sock.sendMessage(b.chat_id, {
                    text: `Your order #${b.seq_no} is ready for pickup/delivery!`,
                });
                stmts.markNotified.run(b.payment_link_id);
            } catch (e) {
                console.error("[NOTIFY]", e.message);
            }
        }
    }, NOTIFY_CHECK_MS);
}

async function startupRecovery(sock) {
    const activeIntents = stmts.getIntentsByStatus.all(JSON.stringify(["ACTIVE"]));
    for (const intent of activeIntents) {
        try {
            const statusData = await rzpGetStatus(intent.payment_link_id);
            if (statusData.status === "paid") {
                const payId = statusData.payments?.[0]?.payment_id || "unknown";
                const { files } = JSON.parse(intent.payload_json);
                let firstSeq = null;
                for (const f of files) {
                    const seq = createRowsFromIntent(f, intent.user_id, intent.chat_id, intent.username, intent.payment_link_id, payId);
                    if (!firstSeq) firstSeq = seq;
                }
                stmts.deleteIntent.run(intent.payment_link_id);
                await sock.sendMessage(intent.chat_id, { text: `Recovered Order #${firstSeq} — payment was already completed!` });
            } else if (["expired", "cancelled"].includes(statusData.status)) {
                stmts.setIntentStatus.run("EXPIRED", intent.payment_link_id);
            }
        } catch (e) {
            console.error("[RECOVERY]", e.message);
        }
    }
}

// ─────────────────────────────────────────────
// MAIN MESSAGE HANDLER
// ─────────────────────────────────────────────
async function handleMessage(sock, msg) {
    if (!msg.message || msg.key.fromMe) return;

    const jid = msg.key.remoteJid;
    const session = getSession(jid);

    // Extract sender info
    const userInfo = {
        id: msg.key.participant || jid,
        username: msg.pushName || jid.split("@")[0],
    };

    // Extract text (plain or button response)
    let text =
        msg.message?.conversation ||
        msg.message?.extendedTextMessage?.text ||
        "";

    // ── Button / Interactive response extraction ─────────────────────────
    // Path 1: native_flow quick_reply (most common with button-helper)
    const nativeFlow = msg.message?.interactiveResponseMessage?.nativeFlowResponseMessage;
    if (nativeFlow) {
        try {
            const parsed = JSON.parse(nativeFlow.paramsJson || "{}");
            if (parsed.id) text = parsed.id;
            else if (parsed.display_text) text = parsed.display_text;
        } catch (e) { console.error("[BTN]", e.message); }
    }

    // Path 2: templateButtonReplyMessage
    const templateReply = msg.message?.templateButtonReplyMessage;
    if (templateReply) text = templateReply.selectedId || templateReply.selectedDisplayText || text;

    // Path 3: buttonsResponseMessage
    const buttonsResponse = msg.message?.buttonsResponseMessage;
    if (buttonsResponse) text = buttonsResponse.selectedButtonId || buttonsResponse.selectedDisplayText || text;

    // Path 4: listResponseMessage
    const listResponse = msg.message?.listResponseMessage;
    if (listResponse) text = listResponse.singleSelectReply?.selectedRowId || listResponse.title || text;

    text = (text || "").trim();

    // ── COMMANDS ─────────────────────────────────────────────
    if (text.toLowerCase() === "!start") {
        SESSIONS.delete(jid);
        return sock.sendMessage(jid, { text: "Print Service\nSend a PDF or document to begin." });
    }

    if (text.toLowerCase() === "!urgent") {
        if (!session.files.length) return sock.sendMessage(jid, { text: "Send a file first." });
        session.files[session.currentIndex].urgent = true;
        return sock.sendMessage(jid, { text: "Marked as urgent (+₹5)." });
    }

    if (text.toLowerCase() === "!recover") {
        await startupRecovery(sock);
        const pending = stmts.pendingOrders.all(jid);
        if (!pending.length) return sock.sendMessage(jid, { text: "No pending orders." });
        for (const r of pending) {
            await sock.sendMessage(jid, { text: `Order #${r.seq_no} pending — type !refund ${r.seq_no} to cancel.` });
        }
        return;
    }

    if (text.toLowerCase().startsWith("!refund ")) {
        const seqNo = text.slice(8).trim();
        const order = db.prepare("SELECT * FROM orders WHERE seq_no=? AND chat_id=?").get(seqNo, jid);
        if (!order) return sock.sendMessage(jid, { text: "Order not found." });
        if (order.printing_status === "printed") return sock.sendMessage(jid, { text: "Already printed — cannot refund." });
        await sock.sendMessage(jid, { text: "Refunding..." });
        try {
            const { id: rid } = await rzpRefund(order.payment_id, order.amount);
            db.prepare("DELETE FROM orders WHERE seq_no=? AND chat_id=?").run(seqNo, jid);
            return sock.sendMessage(jid, { text: `Refunded ₹${order.amount}. (ID: ${rid})\nCredit in 5-7 days.` });
        } catch (e) {
            return sock.sendMessage(jid, { text: `Refund failed: ${e.message}` });
        }
    }

    // ── FILE HANDLING ─────────────────────────────────────────
    const isDocument = !!msg.message?.documentMessage;
    const isImage = !!msg.message?.imageMessage;

    if (isDocument || isImage) {
        session.downloadingCount++;
        try {
            await sock.sendMessage(jid, { text: "⏳ Processing…" });

            let buffer;
            try {
                buffer = await downloadMediaMessage(msg, "buffer", {}, { logger: pino({ level: "silent" }) });
            } catch (e) {
                console.error("[DOWNLOAD]", e.message);
                return sock.sendMessage(jid, { text: "Download failed. Try again." });
            }

            const origName = isDocument
                ? (msg.message.documentMessage.fileName || `doc_${Date.now()}`)
                : `photo_${Date.now()}.jpg`;
            const safeName = origName.replace(/[^A-Za-z0-9._-]+/g, "_");
            let localPath = path.join(DATA_DIR, `${uuidv4().slice(0, 8)}_${safeName}`);
            fs.writeFileSync(localPath, buffer);

            let displayName = safeName;
            const ext = path.extname(localPath).toLowerCase();

            // Office → PDF conversion
            if ([".docx", ".doc", ".pptx", ".ppt"].includes(ext)) {
                const pdfPath = await convertToPdf(localPath);
                if (!pdfPath) {
                    return sock.sendMessage(jid, { text: "Conversion failed. Ensure MS Office is installed." });
                }
                try { fs.unlinkSync(localPath); } catch { }
                localPath = pdfPath;
                displayName = path.basename(pdfPath);
            }

            let pageCount = 1;
            if (localPath.endsWith(".pdf")) {
                pageCount = (await getPdfPageCount(localPath)) || 1;
            }

            session.files.push({
                filename: displayName,
                filePath: localPath,
                totalPages: pageCount,
                colorPages: 0,
                bwPages: 0,
                urgent: false,
                copies: 1,
                backToBack: false,
                spec: null,
            });

            await sock.sendMessage(jid, { text: `✅ *${displayName}* added (${pageCount} page${pageCount !== 1 ? "s" : ""}).` });

            // If we're mid-flow, just queue it; otherwise start config only if all downloads finished
            if (session.downloadingCount <= 1) { // This is the last one finishing
                if (!session.awaiting) {
                    await startNextConfig(sock, jid, session);
                } else {
                    await sock.sendMessage(jid, { text: `📂 Queued for later. Finish configuring the current file first.` });
                }
            } else {
                await sock.sendMessage(jid, { text: `📂 Queued for later. Finish configuring the current file first.` });
            }
        } finally {
            session.downloadingCount--;
        }
        return;
    }

    // ── TEXT / STATE MACHINE ──────────────────────────────────
    if (text && session.awaiting) {
        await processInput(sock, jid, session, text, userInfo);
    } else if (text && !session.awaiting) {
        await sock.sendMessage(jid, { text: "Send a file to get started, or type *!start* to reset." });
    }
}

// ─────────────────────────────────────────────
// BAILEYS CONNECTION
// ─────────────────────────────────────────────
async function connectToWhatsApp() {
    const { version, isLatest } = await fetchLatestBaileysVersion();
    console.log(`📡 WhatsApp Web v${version.join(".")} (latest: ${isLatest})`);

    const { state, saveCreds } = await useMultiFileAuthState("auth_info_baileys");

    const sock = makeWASocket({
        version,
        auth: state,
        logger: pino({ level: "silent" }),
        generateHighQualityLinkPreview: false,
    });

    sock.ev.on("creds.update", saveCreds);

    sock.ev.on("connection.update", async (update) => {
        const { connection, lastDisconnect, qr } = update;

        if (qr) {
            qrcode.generate(qr, { small: true });
            console.log("📱 Scan the QR code above with WhatsApp → Linked Devices.");
        }

        if (connection === "close") {
            const code = new Boom(lastDisconnect?.error)?.output?.statusCode;
            console.log(`[CONN] Closed — code: ${code}`);
            if (code !== DisconnectReason.loggedOut) {
                setTimeout(connectToWhatsApp, 3000);
            } else {
                console.log("❌ Logged out. Delete auth_info_baileys/ and restart to re-link.");
            }
        } else if (connection === "open") {
            console.log("✅ Bot connected and ready!");
            startPeriodicJobs(sock);
            setTimeout(() => startupRecovery(sock), 5000);
        }
    });

    sock.ev.on("messages.upsert", async ({ messages, type }) => {
        if (type !== "notify") return;
        
        for (const msg of messages) {
            try {
                await handleMessage(sock, msg);
            } catch (e) {
                console.error("[MSG_HANDLER]", e);
            }
        }
    });
}

connectToWhatsApp();