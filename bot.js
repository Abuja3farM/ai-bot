import TelegramBot from "node-telegram-bot-api";
import fs from "fs";
import path from "path";
import dotenv from "dotenv";
import crypto from "crypto";

import pdfParse from "pdf-parse";
import PDFDocument from "pdfkit";
import mammoth from "mammoth";
import xlsx from "xlsx";
import { Document, Packer, Paragraph, TextRun } from "docx";

import { execFile } from "child_process";
import { promisify } from "util";
const execFileAsync = promisify(execFile);

dotenv.config();

// ============ ENV ============
const BOT_TOKEN = process.env.BOT_TOKEN || "";
const ADMIN_ID = Number(process.env.ADMIN_ID || 0);

const DEEPSEEK_API_KEY = process.env.DEEPSEEK_API_KEY || "";
const DEEPSEEK_BASE_URL = (process.env.DEEPSEEK_BASE_URL || "https://api.deepseek.com/v1").replace(/\/$/, "");

const MODEL_CHAT = process.env.MODEL_CHAT || "deepseek-chat";
const MODEL_CODE = process.env.MODEL_CODE || "deepseek-coder";

const STREAM = (process.env.STREAM || "1") === "1";
const EDIT_EVERY_MS = Number(process.env.EDIT_EVERY_MS || 700);

const USERS_FILE = "./users.json";
const MEMORY_DIR = "./memory";
const UPLOADS_DIR = "./uploads";

const DEFAULT_MODE = "auto"; // auto | chat | code
const PLANS = { trial: 3, week: 7, half: 15, month: 30 };

const MEMORY_NORMAL_LIMIT = Number(process.env.MEMORY_NORMAL_LIMIT || 3);
const MEMORY_DEV_LIMIT = Number(process.env.MEMORY_DEV_LIMIT || 8);

// ملفات كبيرة
const MAX_INLINE_BYTES = Number(process.env.MAX_INLINE_BYTES || 700 * 1024);
const MAX_ANALYZE_BYTES = Number(process.env.MAX_ANALYZE_BYTES || 4 * 1024 * 1024);
const CHUNK_CHARS = Number(process.env.CHUNK_CHARS || 14000);
const MAX_CHUNKS = Number(process.env.MAX_CHUNKS || 8);

// صور OCR
const ENABLE_OCR = (process.env.ENABLE_OCR || "1") === "1";

// صوت STT
const ENABLE_STT = (process.env.ENABLE_STT || "0") === "1";
const STT_URL = process.env.STT_URL || "";
const STT_API_KEY = process.env.STT_API_KEY || "";
const FFMPEG_PATH = process.env.FFMPEG_PATH || "ffmpeg";

const SUB_CONTACT = process.env.SUB_CONTACT || "@mahmoud963s";
const SUB_CONTACT_URL = process.env.SUB_CONTACT_URL || "https://t.me/mahmoud963s";

if (!BOT_TOKEN) throw new Error("BOT_TOKEN missing");
if (!ADMIN_ID) throw new Error("ADMIN_ID missing");
if (!DEEPSEEK_API_KEY) throw new Error("DEEPSEEK_API_KEY missing");

// ============ BOT ============
const bot = new TelegramBot(BOT_TOKEN, {
  polling: { interval: 300, autoStart: true, params: { timeout: 10 } },
});

if (!fs.existsSync(MEMORY_DIR)) fs.mkdirSync(MEMORY_DIR);
if (!fs.existsSync(UPLOADS_DIR)) fs.mkdirSync(UPLOADS_DIR);

// ============ JSON SAFE ============
function safeReadJson(filePath, fallbackObj = {}) {
  try {
    if (!fs.existsSync(filePath)) {
      fs.writeFileSync(filePath, JSON.stringify(fallbackObj, null, 2), "utf8");
      return fallbackObj;
    }
    const raw = fs.readFileSync(filePath, "utf8").trim();
    if (!raw) return fallbackObj;
    return JSON.parse(raw);
  } catch {
    fs.writeFileSync(filePath, JSON.stringify(fallbackObj, null, 2), "utf8");
    return fallbackObj;
  }
}
function safeWriteJson(filePath, data) {
  fs.writeFileSync(filePath, JSON.stringify(data, null, 2), "utf8");
}

// ============ DATES ============
function todayStr() {
  return new Date().toISOString().slice(0, 10);
}
function addDaysFrom(dateStr, days) {
  const d = new Date(dateStr + "T00:00:00Z");
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
function addDaysFromToday(days) {
  return addDaysFrom(todayStr(), days);
}
function daysLeft(expiresAt) {
  try {
    const now = new Date(todayStr() + "T00:00:00Z").getTime();
    const exp = new Date(expiresAt + "T00:00:00Z").getTime();
    return Math.ceil((exp - now) / (24 * 60 * 60 * 1000));
  } catch {
    return null;
  }
}

// ============ SUBS ============
function loadUsers() {
  return safeReadJson(USERS_FILE, {});
}
function saveUsers(data) {
  safeWriteJson(USERS_FILE, data);
}
function ensureUser(userId) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  if (!users[userId].mode) users[userId].mode = DEFAULT_MODE;
  if (typeof users[userId].devMode !== "boolean") users[userId].devMode = false;
  if (typeof users[userId].boostNext !== "boolean") users[userId].boostNext = false;
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];

  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  saveUsers(users);
  return users[userId];
}
function isAllowed(userId) {
  const users = loadUsers();
  const u = users[userId];
  if (!u?.expiresAt) return false;
  return todayStr() <= u.expiresAt;
}
function resetDailyIfNeeded(u) {
  if (!u.daily || u.daily.date !== todayStr()) {
    u.daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  }
}

// ✅ نفس الميزات لكل الباقات… الفرق فقط بعدد الرسائل اليومية
function planLimits(plan) {
  const map = {
    trial: { msgs: 30, files: 25, ocr: 25, voice: 25 },  // 3 أيام: 30 رسالة/يوم
    week:  { msgs: 70, files: 99, ocr: 99, voice: 99 },  // 7 أيام: 70 رسالة/يوم
    half:  { msgs: 150, files: 999, ocr: 999, voice: 999 }, // 15 يوم: 150 رسالة/يوم
    month: { msgs: 400, files: 9999, ocr: 9999, voice: 9999 }  // 30 يوم: 400 رسالة/يوم
  };
  return map[plan] || map.trial;
}

// ============ BONUS (عدة أيام) ============
function pruneBonuses(u) {
  if (!Array.isArray(u.bonuses)) return;
  u.bonuses = u.bonuses.filter(b => b?.to && todayStr() <= b.to);
}
function getActiveMsgBonusLimit(u) {
  if (!Array.isArray(u.bonuses)) return null;
  pruneBonuses(u);
  let best = null;
  for (const b of u.bonuses) {
    if (!b?.from || !b?.to) continue;
    if (todayStr() >= b.from && todayStr() <= b.to) {
      const v = Number(b.msgs || 0);
      if (v > 0 && (best == null || v > best)) best = v;
    }
  }
  return best;
}
function addMsgBonusDays(userId, msgsLimit, days) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];

  const from = todayStr();
  const to = addDaysFrom(from, Math.max(1, Number(days)) - 1);

  users[userId].bonuses.push({ from, to, msgs: Number(msgsLimit) });
  saveUsers(users);
  return { from, to };
}

// ============ LIMIT CHECK ============
function canUse(userId, kind) {
  const users = loadUsers();
  const u = users[userId];

  if (!u?.expiresAt || todayStr() > u.expiresAt) return { ok: false, reason: "⛔ اشتراكك غير فعّال." };

  resetDailyIfNeeded(u);
  pruneBonuses(u);

  const limBase = planLimits(u.plan || "trial");
  const bonusMsgs = getActiveMsgBonusLimit(u);
  const lim = { ...limBase, msgs: Math.max(limBase.msgs, bonusMsgs ?? 0) };

  if (kind === "msg" && u.daily.msgs >= lim.msgs) return { ok: false, reason: "⛔ وصلت حد الرسائل اليومي لخُطتك." };
  if (kind === "file" && u.daily.files >= lim.files) return { ok: false, reason: "⛔ وصلت حد الملفات اليومي لخُطتك." };
  if (kind === "ocr" && u.daily.ocr >= lim.ocr) return { ok: false, reason: "⛔ وصلت حد OCR اليومي لخُطتك." };
  if (kind === "voice" && u.daily.voice >= lim.voice) return { ok: false, reason: "⛔ وصلت حد الصوتيات اليومي لخُطتك." };

  saveUsers(users);
  return { ok: true, user: u, users, lim };
}
function incUse(users, userId, kind) {
  const u = users[userId];
  resetDailyIfNeeded(u);
  if (kind === "msg") u.daily.msgs++;
  if (kind === "file") u.daily.files++;
  if (kind === "ocr") u.daily.ocr++;
  if (kind === "voice") u.daily.voice++;
  saveUsers(users);
}

// ============ MODE / DEV / BOOST ============
function getUserMode(userId) {
  const users = loadUsers();
  return users[userId]?.mode || DEFAULT_MODE;
}
function setUserMode(userId, mode) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  users[userId].mode = mode;
  if (typeof users[userId].devMode !== "boolean") users[userId].devMode = false;
  if (typeof users[userId].boostNext !== "boolean") users[userId].boostNext = false;
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];
  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  saveUsers(users);
}
function looksLikeCode(text) {
  const t = (text || "").toLowerCase();
  const codeSignals = [
    "```","code","كود","برمجة","function","class","import","export",
    "const ","let ","var ","error","exception","traceback","bug","fix",
    ".js",".ts",".py",".java",".cpp","node","npm","sql","api"
  ];
  return codeSignals.some((s) => t.includes(s)) || /[{}`;$]/.test(t);
}
function getDevMode(userId) {
  const users = loadUsers();
  return users[userId]?.devMode === true;
}
function setDevMode(userId, val) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  users[userId].devMode = !!val;
  if (!users[userId].mode) users[userId].mode = DEFAULT_MODE;
  if (typeof users[userId].boostNext !== "boolean") users[userId].boostNext = false;
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];
  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  saveUsers(users);
}
function getBoostNext(userId) {
  const users = loadUsers();
  return users[userId]?.boostNext === true;
}
function setBoostNext(userId, val) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  users[userId].boostNext = !!val;
  if (!users[userId].mode) users[userId].mode = DEFAULT_MODE;
  if (typeof users[userId].devMode !== "boolean") users[userId].devMode = false;
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];
  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  saveUsers(users);
}
function resolveModel(userId, userText) {
  const mode = getUserMode(userId);
  const boost = getBoostNext(userId);

  if (mode === "code") return MODEL_CODE;
  if (mode === "chat") return MODEL_CHAT;
  if (boost) return MODEL_CODE;

  if (looksLikeCode(userText)) return MODEL_CODE;
  return MODEL_CHAT;
}

// ============ MEMORY ============
function memoryFile(userId) {
  return path.join(MEMORY_DIR, `${userId}.json`);
}
function loadMemory(userId) {
  return safeReadJson(memoryFile(userId), []);
}
function saveMemory(userId, messages, limit) {
  safeWriteJson(memoryFile(userId), messages.slice(-limit));
}
function resetMemory(userId) {
  const f = memoryFile(userId);
  if (fs.existsSync(f)) fs.unlinkSync(f);
}

// ============ UPLOADS ============
function randomId(len = 10) {
  return crypto.randomBytes(Math.ceil(len / 2)).toString("hex").slice(0, len);
}
function userUploadsDir(userId) {
  const dir = path.join(UPLOADS_DIR, String(userId));
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  return dir;
}
function registerUpload(userId, meta) {
  const users = loadUsers();
  users[userId] = users[userId] || {};
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  users[userId].uploads.unshift(meta);
  users[userId].uploads = users[userId].uploads.slice(0, 10);
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];
  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };
  saveUsers(users);
}
function getUploads(userId) {
  const users = loadUsers();
  return Array.isArray(users[userId]?.uploads) ? users[userId].uploads : [];
}
function chunkString(str, size) {
  const out = [];
  for (let i = 0; i < str.length; i += size) out.push(str.slice(i, i + size));
  return out;
}
function guessExt(filename = "") {
  const m = filename.toLowerCase().match(/\.[a-z0-9]+$/);
  return m ? m[0] : "";
}

// ============ OCR ============
let ocrRecognize = null;
async function ensureOCR() {
  if (!ENABLE_OCR) return;
  if (ocrRecognize) return;
  try {
    const tesseract = await import("tesseract.js");
    ocrRecognize = tesseract.recognize;
  } catch {
    ocrRecognize = null;
  }
}
async function runOCR(imageBuffer) {
  if (!ENABLE_OCR) return "";
  await ensureOCR();
  if (!ocrRecognize) return "";
  const { data } = await ocrRecognize(imageBuffer, "eng+ara+tur");
  return (data?.text || "").trim();
}

// ============ STT (OGG -> WAV -> STT_URL) ============
async function oggToWav16kMono(oggBuffer, outWavPath) {
  const tmpOgg = outWavPath.replace(/\.wav$/i, ".ogg");
  fs.writeFileSync(tmpOgg, oggBuffer);

  await execFileAsync(FFMPEG_PATH, [
    "-y",
    "-i", tmpOgg,
    "-ar", "16000",
    "-ac", "1",
    "-c:a", "pcm_s16le",
    outWavPath
  ]);

  try { fs.unlinkSync(tmpOgg); } catch {}
}

async function transcribeAudioWhisperStyle(oggBuffer) {
  if (!ENABLE_STT || !STT_URL) return "";

  const dir = path.join(UPLOADS_DIR, "_tmp");
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  const id = randomId(10);
  const wavPath = path.join(dir, `stt_${id}.wav`);

  try {
    await oggToWav16kMono(oggBuffer, wavPath);
    const wavBuf = fs.readFileSync(wavPath);

    const form = new FormData();
    form.append("file", new Blob([wavBuf]), "audio.wav");

    const headers = {};
    if (STT_API_KEY) headers["Authorization"] = `Bearer ${STT_API_KEY}`;

    // retry بسيط
    for (let i = 0; i < 2; i++) {
      const r = await fetch(STT_URL, { method: "POST", headers, body: form });
      if (!r.ok) continue;

      const data = await r.json().catch(() => null);
      const text = (data?.text || data?.transcript || "").trim();
      if (text) return text;
    }
    return "";
  } finally {
    try { fs.unlinkSync(wavPath); } catch {}
  }
}

// ============ TELEGRAM FILE DOWNLOAD ============
async function downloadTelegramFile(fileId) {
  const file = await bot.getFile(fileId);
  const fileUrl = `https://api.telegram.org/file/bot${BOT_TOKEN}/${file.file_path}`;
  const r = await fetch(fileUrl);
  if (!r.ok) throw new Error(`Download failed: ${r.status}`);
  const buf = Buffer.from(await r.arrayBuffer());
  return { buffer: buf, filePath: file.file_path, fileUrl };
}

// ============ NO SUB ============
function noSubMessage(userId) {
  return (
    "⛔ ليس لديك اشتراك.\n\n" +
    "🆔 هذا هو ID الخاص بك:\n" +
    `${userId}\n\n` +
    "📩 أرسل هذا الـ ID إلى هذا الحساب لتفعيل الاشتراك:\n" +
    SUB_CONTACT
  );
}
function noSubMarkup(userId) {
  return {
    inline_keyboard: [
      [{ text: "📩 تفعيل الاشتراك", url: SUB_CONTACT_URL }],
      [{ text: "🆔 نسخ ID", callback_data: `nosub:sendid:${userId}` }],
    ],
  };
}

// ============ HTML (COPY CODE) ============
function escapeHtml(s) {
  return String(s).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}
function markdownToHtmlWithCode(md) {
  const text = String(md || "");
  const parts = text.split("```");
  let html = "";
  for (let i = 0; i < parts.length; i++) {
    if (i % 2 === 0) html += escapeHtml(parts[i]);
    else {
      const block = parts[i];
      const lines = block.split("\n");
      let startIndex = 0;
      if (lines.length > 1 && lines[0].trim().length <= 20 && /^[a-zA-Z0-9.+#_-]+$/.test(lines[0].trim())) startIndex = 1;
      const code = lines.slice(startIndex).join("\n");
      html += `\n<pre><code>${escapeHtml(code)}</code></pre>\n`;
    }
  }
  return html;
}
async function sendLongHtml(chatId, html) {
  const maxLen = 3800;
  const lines = String(html).split("\n");
  let cur = "";
  const chunks = [];
  for (const ln of lines) {
    if ((cur + "\n" + ln).length > maxLen) {
      chunks.push(cur);
      cur = ln;
    } else cur += (cur ? "\n" : "") + ln;
  }
  if (cur) chunks.push(cur);
  for (const c of chunks) await bot.sendMessage(chatId, c || "…", { parse_mode: "HTML" });
}
function limitText(s, max = 3900) {
  const t = String(s || "");
  if (t.length <= max) return t;
  return t.slice(0, max - 30) + "\n...\n(تم الاختصار)";
}
async function sendMaybeLong(chatId, text) {
  const maxLen = 3800;
  const chunks = chunkString(String(text || ""), maxLen);
  for (const c of chunks) await bot.sendMessage(chatId, c || "…");
}

// ============ UI KEYBOARDS ============
function modeKeyboard(userId) {
  const currentMode = getUserMode(userId);
  const boost = getBoostNext(userId);
  const mark = (m) => (currentMode === m ? "✅ " : "");
  const boostMark = boost ? "✅ " : "";
  return {
    inline_keyboard: [
      [
        { text: `${mark("auto")}Auto`, callback_data: "mode:set:auto" },
        { text: `${mark("chat")}Chat`, callback_data: "mode:set:chat" },
        { text: `${mark("code")}Code`, callback_data: "mode:set:code" },
      ],
      [
        { text: `${boostMark}🚀 Boost (Next Code)`, callback_data: "boost:toggle" },
        { text: "🗑️ Reset Memory", callback_data: "mem:reset" },
      ],
      [
        { text: "📁 ملفاتي", callback_data: "files:list" },
        { text: "📤 Send Last", callback_data: "files:sendlast" },
      ],
    ],
  };
}
function plansKeyboard(prefix, userId) {
  return {
    inline_keyboard: [
      [
        { text: "trial (3)", callback_data: `${prefix}:trial:${userId}` },
        { text: "week (7)", callback_data: `${prefix}:week:${userId}` },
      ],
      [
        { text: "half (15)", callback_data: `${prefix}:half:${userId}` },
        { text: "month (30)", callback_data: `${prefix}:month:${userId}` },
      ],
      [{ text: "❌ إلغاء", callback_data: `${prefix}:cancel:${userId}` }],
    ],
  };
}
function panelKeyboard() {
  const selfDev = getDevMode(ADMIN_ID);
  return {
    inline_keyboard: [
      [{ text: selfDev ? "🧠 Dev (أنا): ON — إيقاف" : "🧠 Dev (أنا): OFF — تشغيل", callback_data: "admin:devself:toggle" }],
      [{ text: "🧠 Dev لمستخدم (ID)", callback_data: "panel:devuser" }],
      [{ text: "➕ إضافة اشتراك", callback_data: "panel:add" }],
      [{ text: "⏳ تمديد اشتراك", callback_data: "panel:extend" }],
      [{ text: "🔎 عرض اشتراك مستخدم", callback_data: "panel:lookup" }],
      [{ text: "🗑️ حذف مستخدم", callback_data: "panel:delete" }],
      [{ text: "📈 المستخدمين الفعّالين", callback_data: "panel:active" }],
    ],
  };
}
async function tryGetUserInfo(userId) {
  try {
    const chat = await bot.getChat(Number(userId));
    const username = chat.username ? `@${chat.username}` : null;
    const fullName = [chat.first_name, chat.last_name].filter(Boolean).join(" ").trim();
    return { username, fullName: fullName || null };
  } catch {
    return { username: null, fullName: null };
  }
}
function devUserKeyboard(userId) {
  const on = getDevMode(userId);
  return {
    inline_keyboard: [
      [{ text: on ? "🧠 Dev: ON — إيقاف" : "🧠 Dev: OFF — تشغيل", callback_data: `admin:devuser:toggle:${userId}` }],
      [{ text: "⬅️ رجوع للوحة التحكم", callback_data: "admin:backpanel" }],
    ],
  };
}

// ============ DEEPSEEK API ============
async function deepseekChatOnce({ model, messages, max_tokens, temperature }) {
  const r = await fetch(`${DEEPSEEK_BASE_URL}/chat/completions`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${DEEPSEEK_API_KEY}`,
    },
    body: JSON.stringify({
      model,
      messages,
      temperature: temperature ?? 0.25,
      max_tokens: max_tokens ?? 700,
      stream: false,
    }),
  });

  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`DeepSeek HTTP ${r.status} ${txt}`);
  }
  const data = await r.json();
  return data?.choices?.[0]?.message?.content ?? "";
}

async function deepseekChatStream({ model, messages, max_tokens, temperature, onDelta }) {
  const r = await fetch(`${DEEPSEEK_BASE_URL}/chat/completions`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${DEEPSEEK_API_KEY}`,
    },
    body: JSON.stringify({
      model,
      messages,
      temperature: temperature ?? 0.25,
      max_tokens: max_tokens ?? 900,
      stream: true,
    }),
  });

  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`DeepSeek HTTP ${r.status} ${txt}`);
  }

  if (r.body && typeof r.body.getReader === "function") {
    const reader = r.body.getReader();
    const decoder = new TextDecoder("utf-8");
    let buffer = "";

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;

      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split("\n");
      buffer = lines.pop() || "";

      for (const line of lines) {
        const trimmed = line.trim();
        if (!trimmed.startsWith("data:")) continue;
        const payload = trimmed.slice(5).trim();
        if (payload === "[DONE]") return;

        try {
          const obj = JSON.parse(payload);
          const delta = obj?.choices?.[0]?.delta?.content;
          if (delta) onDelta(delta);
        } catch {}
      }
    }
    return;
  }

  let buffer = "";
  for await (const chunk of r.body) {
    buffer += chunk.toString("utf8");
    const lines = buffer.split("\n");
    buffer = lines.pop() || "";

    for (const line of lines) {
      const trimmed = line.trim();
      if (!trimmed.startsWith("data:")) continue;
      const payload = trimmed.slice(5).trim();
      if (payload === "[DONE]") return;

      try {
        const obj = JSON.parse(payload);
        const delta = obj?.choices?.[0]?.delta?.content;
        if (delta) onDelta(delta);
      } catch {}
    }
  }
}

// ============ LARGE FILE ANALYSIS ============
async function summarizeLargeText(text, purpose) {
  const chunks = chunkString(text, CHUNK_CHARS).slice(0, MAX_CHUNKS);
  const langRule = "رد دائمًا بنفس لغة المستخدم.";

  const summaries = [];
  for (let i = 0; i < chunks.length; i++) {
    const prompt = [
      { role: "system", content: `${langRule}\nلخص الجزء بنقاط واضحة.` },
      { role: "user", content: `جزء ${i + 1}/${chunks.length}:\n\n${chunks[i]}` },
    ];
    const s = await deepseekChatOnce({
      model: MODEL_CODE,
      messages: prompt,
      temperature: 0.2,
      max_tokens: 550,
    });
    summaries.push(`- [Chunk ${i + 1}] ${s}`.trim());
  }

  const combined = summaries.join("\n\n");
  const finalPrompt = [
    { role: "system", content: `${langRule}\nحلّل بناءً على الملخصات فقط: خلاصة + نقاط مهمة + ملاحظات + اقتراحات + خطوات.` },
    { role: "user", content: `${purpose}\n\nملخصات:\n${combined}` },
  ];

  const final = await deepseekChatOnce({
    model: MODEL_CODE,
    messages: finalPrompt,
    temperature: 0.2,
    max_tokens: 1100,
  });

  return final;
}

// ============ FILE PARSERS ============
async function extractTextFromPDF(buffer) {
  const data = await pdfParse(buffer);
  return (data?.text || "").trim();
}
async function extractTextFromDocx(buffer) {
  const result = await mammoth.extractRawText({ buffer });
  return (result?.value || "").trim();
}
function extractTextFromXlsx(buffer) {
  const wb = xlsx.read(buffer, { type: "buffer" });
  const sheetNames = wb.SheetNames || [];
  const out = [];
  for (const name of sheetNames) {
    const ws = wb.Sheets[name];
    const csv = xlsx.utils.sheet_to_csv(ws);
    out.push(`=== Sheet: ${name} ===\n${csv}`);
  }
  return out.join("\n\n").trim();
}

// ============ FILE EDIT OUTPUT ============
function makePdfFromText(text, outPath) {
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({ size: "A4", margin: 50 });
    const stream = fs.createWriteStream(outPath);
    doc.pipe(stream);
    doc.fontSize(12).text(text || "", { align: "left" });
    doc.end();
    stream.on("finish", resolve);
    stream.on("error", reject);
  });
}
async function makeDocxFromText(text, outPath) {
  const paragraphs = String(text || "")
    .split("\n")
    .map((line) => new Paragraph({ children: [new TextRun(line)] }));

  const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
  const buf = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buf);
}
function makeXlsxFromCsvText(csvText, outPath) {
  const rows = String(csvText || "")
    .trim()
    .split("\n")
    .map((r) => r.split(","));
  const ws = xlsx.utils.aoa_to_sheet(rows);
  const wb = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(wb, ws, "Sheet1");
  xlsx.writeFile(wb, outPath);
}

// ============ AI CORE ============
function systemPromptForUser(userId) {
  const dev = getDevMode(userId);
  if (dev) {
    return "أنت مساعد خبير. اكتب حلولًا دقيقة جدًا وخطوات تنفيذ. رد بنفس لغة المستخدم.";
  }
  return "أنت مساعد مفيد. رد بشكل واضح ومباشر وبنفس لغة المستخدم.";
}
async function aiReply({ userId, userText, extraContext }) {
  const model = resolveModel(userId, userText);
  const dev = getDevMode(userId);
  const memLimit = dev ? MEMORY_DEV_LIMIT : MEMORY_NORMAL_LIMIT;

  const memory = loadMemory(userId);
  const sys = systemPromptForUser(userId);

  const messages = [
    { role: "system", content: sys },
    ...memory,
    ...(extraContext ? [{ role: "system", content: `سياق إضافي:\n${extraContext}` }] : []),
    { role: "user", content: userText },
  ];

  if (getBoostNext(userId)) setBoostNext(userId, false);

  if (!STREAM) {
    const content = await deepseekChatOnce({ model, messages, max_tokens: dev ? 1100 : 800, temperature: 0.25 });
    const newMem = [...memory, { role: "user", content: userText }, { role: "assistant", content }];
    saveMemory(userId, newMem, memLimit);
    return { content, streamed: false };
  }

  return { content: "", streamed: true, model, messages, memLimit, memory, userText };
}

// ============ COMMANDS ============
bot.onText(/\/start/, (msg) => {
  const id = msg.from.id;
  bot.sendMessage(
    msg.chat.id,
    "🤖 أهلاً بك!\n\n🆔 ID الخاص بك:\n" +
      `${id}\n\n📩 لتفعيل الاشتراك أرسل الـID إلى:\n${SUB_CONTACT}\n\n📜 /help\n🎛️ /mode\n📦 /status`,
    { reply_markup: { inline_keyboard: [[{ text: "📩 تفعيل الاشتراك", url: SUB_CONTACT_URL }]] } }
  );
});

bot.onText(/\/help/, (msg) => {
  bot.sendMessage(
    msg.chat.id,
`📜 أوامرك:
/status — حالة الاشتراك + الرصيد اليومي
/reset — مسح الذاكرة
/mode — Auto/Chat/Code + Boost
/filelist — عرض آخر ملفات
/getfile N — إرسال ملف رقم N
/sendlast — إرسال آخر ملف
/analyze N — تحليل ملف رقم N
/edit N <طلبك> — تعديل ملف رقم N وإرجاع نسخة جديدة

📷 الصور:
- OCR لاستخراج النص من الصورة ثم تحليل النص

🎤 الصوت:
- حفظ الصوت + STT (ENABLE_STT + STT_URL)

👑 أوامر الأدمن:
/sub ID plan
/panel
/bonus ID LIMIT DAYS   (مثال: /bonus 123 50 4)`
  );
});

bot.onText(/\/status/, (msg) => {
  const users = loadUsers();
  const user = users[msg.from.id];
  if (!user) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });

  resetDailyIfNeeded(user);
  pruneBonuses(user);

  const left = daysLeft(user.expiresAt);
  const mode = getUserMode(msg.from.id);
  const dev = getDevMode(msg.from.id);
  const boost = getBoostNext(msg.from.id);

  const limBase = planLimits(user.plan || "trial");
  const bonusMsgs = getActiveMsgBonusLimit(user);
  const lim = { ...limBase, msgs: Math.max(limBase.msgs, bonusMsgs ?? 0) };

  bot.sendMessage(
    msg.chat.id,
    `📦 الخطة: ${user.plan}\n📅 ينتهي: ${user.expiresAt}\n⏳ المتبقي: ${left ?? "?"} يوم\n` +
    `🎛️ الوضع: ${String(mode).toUpperCase()}\n🧠 Dev: ${dev ? "ON" : "OFF"}\n🚀 Boost Next: ${boost ? "ON" : "OFF"}\n\n` +
    `📊 استخدام اليوم (${user.daily.date}):\n` +
    `💬 رسائل: ${user.daily.msgs}/${lim.msgs}\n` +
    `📁 ملفات: ${user.daily.files}/${lim.files}\n` +
    `📷 OCR: ${user.daily.ocr}/${lim.ocr}\n` +
    `🎤 صوت: ${user.daily.voice}/${lim.voice}`
  );
});

bot.onText(/\/reset/, (msg) => {
  resetMemory(msg.from.id);
  bot.sendMessage(msg.chat.id, "🗑️ تم مسح ذاكرتك بنجاح");
});

bot.onText(/\/mode/, (msg) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });
  ensureUser(msg.from.id);
  bot.sendMessage(msg.chat.id, "اختر الإعدادات:", { reply_markup: modeKeyboard(msg.from.id) });
});

bot.onText(/\/filelist/, (msg) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });
  const list = getUploads(msg.from.id);
  if (!list.length) return bot.sendMessage(msg.chat.id, "📁 لا يوجد ملفات محفوظة.");

  const lines = list.map((f, i) => {
    const size = f.size ? `${Math.round(f.size / 1024)}KB` : "?";
    return `${i + 1}) ${f.name} — ${size} — ${f.type || "file"} — ${f.savedAt || ""}`;
  });
  bot.sendMessage(msg.chat.id, "📁 آخر ملفاتك:\n\n" + lines.join("\n") + "\n\nاستخدم: /getfile N أو /analyze N أو /edit N طلبك");
});

bot.onText(/\/getfile (.+)/, async (msg, match) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });
  const n = Number((match?.[1] || "").trim());
  const list = getUploads(msg.from.id);
  if (!n || n < 1 || n > list.length) return bot.sendMessage(msg.chat.id, "❌ رقم غير صحيح. استخدم /filelist ثم /getfile N");

  const meta = list[n - 1];
  if (!fs.existsSync(meta.localPath)) return bot.sendMessage(msg.chat.id, "❌ الملف غير موجود على السيرفر.");
  await bot.sendDocument(msg.chat.id, meta.localPath, { caption: `📤 ${meta.name}` });
});

bot.onText(/\/sendlast/, async (msg) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });
  const list = getUploads(msg.from.id);
  if (!list.length) return bot.sendMessage(msg.chat.id, "📁 لا يوجد ملفات محفوظة.");
  const meta = list[0];
  if (!fs.existsSync(meta.localPath)) return bot.sendMessage(msg.chat.id, "❌ الملف غير موجود على السيرفر.");
  await bot.sendDocument(msg.chat.id, meta.localPath, { caption: `📤 ${meta.name}` });
});

bot.onText(/\/analyze (.+)/, async (msg, match) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });

  const check = canUse(msg.from.id, "file");
  if (!check.ok) return bot.sendMessage(msg.chat.id, check.reason);

  const n = Number((match?.[1] || "").trim());
  const list = getUploads(msg.from.id);
  if (!n || n < 1 || n > list.length) return bot.sendMessage(msg.chat.id, "❌ رقم غير صحيح. استخدم /filelist ثم /analyze N");

  const meta = list[n - 1];
  if (!fs.existsSync(meta.localPath)) return bot.sendMessage(msg.chat.id, "❌ الملف غير موجود على السيرفر.");

  try {
    const buf = fs.readFileSync(meta.localPath);
    if (buf.length > MAX_ANALYZE_BYTES) {
      return bot.sendMessage(msg.chat.id, `❌ الملف كبير جدًا للتحليل (>${Math.round(MAX_ANALYZE_BYTES/1024/1024)}MB).`);
    }

    let text = "";
    const ext = guessExt(meta.name);
    if (ext === ".pdf") text = await extractTextFromPDF(buf);
    else if (ext === ".docx") text = await extractTextFromDocx(buf);
    else if (ext === ".xlsx") text = extractTextFromXlsx(buf);
    else text = buf.toString("utf8");

    if (!text.trim()) return bot.sendMessage(msg.chat.id, "❌ ما قدرت أستخرج نص من الملف.");

    incUse(check.users, msg.from.id, "file");

    const purpose = `حلّل الملف التالي: "${meta.name}"`;
    const final = text.length > CHUNK_CHARS
      ? await summarizeLargeText(text, purpose)
      : await deepseekChatOnce({
          model: MODEL_CODE,
          messages: [
            { role: "system", content: "رد بنفس لغة المستخدم. حلّل النص: خلاصة + نقاط مهمة + ملاحظات + اقتراحات." },
            { role: "user", content: `اسم الملف: ${meta.name}\n\nالنص:\n${text}` }
          ],
          temperature: 0.2,
          max_tokens: 1100
        });

    await sendMaybeLong(msg.chat.id, final);
  } catch (e) {
    bot.sendMessage(msg.chat.id, `❌ خطأ في التحليل: ${e?.message || e}`);
  }
});

bot.onText(/\/edit (\d+)\s+([\s\S]+)/, async (msg, match) => {
  if (!isAllowed(msg.from.id)) return bot.sendMessage(msg.chat.id, noSubMessage(msg.from.id), { reply_markup: noSubMarkup(msg.from.id) });

  const check = canUse(msg.from.id, "file");
  if (!check.ok) return bot.sendMessage(msg.chat.id, check.reason);

  const n = Number(match?.[1] || 0);
  const request = String(match?.[2] || "").trim();
  const list = getUploads(msg.from.id);

  if (!n || n < 1 || n > list.length) return bot.sendMessage(msg.chat.id, "❌ رقم غير صحيح. استخدم /filelist ثم /edit N طلبك");
  if (!request) return bot.sendMessage(msg.chat.id, "❌ اكتب طلب التعديل بعد الرقم.");

  const meta = list[n - 1];
  if (!fs.existsSync(meta.localPath)) return bot.sendMessage(msg.chat.id, "❌ الملف غير موجود على السيرفر.");

  try {
    const buf = fs.readFileSync(meta.localPath);
    if (buf.length > MAX_ANALYZE_BYTES) {
      return bot.sendMessage(msg.chat.id, `❌ الملف كبير جدًا للتعديل (>${Math.round(MAX_ANALYZE_BYTES/1024/1024)}MB).`);
    }

    let text = "";
    const ext = guessExt(meta.name);

    if (ext === ".pdf") text = await extractTextFromPDF(buf);
    else if (ext === ".docx") text = await extractTextFromDocx(buf);
    else if (ext === ".xlsx") text = extractTextFromXlsx(buf);
    else text = buf.toString("utf8");

    if (!text.trim()) return bot.sendMessage(msg.chat.id, "❌ ما قدرت أستخرج نص من الملف للتعديل.");

    incUse(check.users, msg.from.id, "file");

    const edited = await deepseekChatOnce({
      model: MODEL_CODE,
      messages: [
        { role: "system", content: "رد بنفس لغة المستخدم. نفّذ طلب المستخدم على النص وأعد النص المعدّل فقط بدون شروحات." },
        { role: "user", content: `اسم الملف: ${meta.name}\nطلب التعديل: ${request}\n\nالنص الأصلي:\n${text}` },
      ],
      temperature: 0.2,
      max_tokens: 1500
    });

    const dir = userUploadsDir(msg.from.id);
    const base = meta.name.replace(/\.[^.]+$/, "");
    const outId = randomId(8);

    let outPath = "";
    let outName = "";

    if (ext === ".pdf") {
      outName = `${base}_edited_${outId}.pdf`;
      outPath = path.join(dir, outName);
      await makePdfFromText(edited, outPath);
    } else if (ext === ".docx") {
      outName = `${base}_edited_${outId}.docx`;
      outPath = path.join(dir, outName);
      await makeDocxFromText(edited, outPath);
    } else if (ext === ".xlsx") {
      const csv = await deepseekChatOnce({
        model: MODEL_CODE,
        messages: [
          { role: "system", content: "أعد جدول CSV فقط بدون أي نص إضافي. الفواصل ',' والأسطر '\\n'." },
          { role: "user", content: `حوّل الناتج التالي لCSV صالح:\n\n${edited}` },
        ],
        temperature: 0.2,
        max_tokens: 1200
      });

      outName = `${base}_edited_${outId}.xlsx`;
      outPath = path.join(dir, outName);
      makeXlsxFromCsvText(csv, outPath);
    } else {
      outName = `${base}_edited_${outId}.txt`;
      outPath = path.join(dir, outName);
      fs.writeFileSync(outPath, edited, "utf8");
    }

    registerUpload(msg.from.id, {
      id: outId,
      name: outName,
      type: "edited",
      size: fs.statSync(outPath).size,
      localPath: outPath,
      savedAt: new Date().toISOString(),
    });

    await bot.sendDocument(msg.chat.id, outPath, { caption: `✅ تم تعديل الملف: ${outName}` });
  } catch (e) {
    bot.sendMessage(msg.chat.id, `❌ خطأ في التعديل: ${e?.message || e}`);
  }
});

// ============ ADMIN COMMANDS ============
bot.onText(/\/sub (\d+)\s+(\w+)/, async (msg, match) => {
  if (msg.from.id !== ADMIN_ID) return;
  const userId = Number(match?.[1] || 0);
  const plan = String(match?.[2] || "").toLowerCase();
  if (!userId || !PLANS[plan]) return bot.sendMessage(msg.chat.id, "❌ الاستخدام: /sub ID trial|week|half|month");

  const users = loadUsers();
  users[userId] = users[userId] || {};
  users[userId].plan = plan;
  users[userId].expiresAt = addDaysFromToday(PLANS[plan]);
  if (!users[userId].mode) users[userId].mode = DEFAULT_MODE;
  if (typeof users[userId].devMode !== "boolean") users[userId].devMode = false;
  if (typeof users[userId].boostNext !== "boolean") users[userId].boostNext = false;
  if (!Array.isArray(users[userId].uploads)) users[userId].uploads = [];
  if (!Array.isArray(users[userId].bonuses)) users[userId].bonuses = [];
  if (!users[userId].daily) users[userId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };

  saveUsers(users);
  const info = await tryGetUserInfo(userId);
  await bot.sendMessage(msg.chat.id, `✅ تم تفعيل ${userId} (${info.username || info.fullName || "Unknown"})\n📦 ${plan}\n📅 ${users[userId].expiresAt}`);
});

bot.onText(/\/bonus (\d+)\s+(\d+)\s+(\d+)/, async (msg, match) => {
  if (msg.from.id !== ADMIN_ID) return;

  const userId = Number(match?.[1] || 0);
  const newLimit = Number(match?.[2] || 0);
  const days = Number(match?.[3] || 0);

  if (!userId || newLimit < 1 || days < 1) {
    return bot.sendMessage(msg.chat.id, "❌ الاستخدام: /bonus USER_ID LIMIT DAYS\nمثال: /bonus 123456789 50 4");
  }

  const { from, to } = addMsgBonusDays(userId, newLimit, days);
  return bot.sendMessage(msg.chat.id, `✅ Bonus للمستخدم ${userId}\n💬 حد الرسائل اليومي: ${newLimit}\n📅 من ${from} إلى ${to}`);
});

bot.onText(/\/panel/, (msg) => {
  if (msg.from.id !== ADMIN_ID) return;
  bot.sendMessage(msg.chat.id, "👑 لوحة التحكم:", { reply_markup: panelKeyboard() });
});

// ============ CALLBACKS (واحد فقط) ============
bot.on("callback_query", async (q) => {
  const chatId = q.message?.chat?.id;
  const userId = q.from?.id;
  const data = q.data || "";
  if (!chatId) return;

  try {
    // nosub
    if (data.startsWith("nosub:sendid:")) {
      const id = data.split(":").pop();
      await bot.answerCallbackQuery(q.id, { text: "✅ انسخ الـID وأرسله للتفعيل" });
      await bot.sendMessage(chatId, `🆔 ID الخاص بك:\n${id}`);
      return;
    }

    // mode
    if (data.startsWith("mode:set:")) {
      if (!isAllowed(userId)) {
        await bot.answerCallbackQuery(q.id, { text: "⛔ لا يوجد اشتراك" });
        await bot.sendMessage(chatId, noSubMessage(userId), { reply_markup: noSubMarkup(userId) });
        return;
      }
      const mode = data.split(":").pop();
      setUserMode(userId, mode);
      await bot.answerCallbackQuery(q.id, { text: `✅ تم التغيير إلى ${mode}` });
      await bot.editMessageReplyMarkup(modeKeyboard(userId), { chat_id: chatId, message_id: q.message.message_id });
      return;
    }

    if (data === "boost:toggle") {
      if (!isAllowed(userId)) return;
      setBoostNext(userId, !getBoostNext(userId));
      await bot.answerCallbackQuery(q.id, { text: "🚀 تم" });
      await bot.editMessageReplyMarkup(modeKeyboard(userId), { chat_id: chatId, message_id: q.message.message_id });
      return;
    }

    if (data === "mem:reset") {
      if (!isAllowed(userId)) return;
      resetMemory(userId);
      await bot.answerCallbackQuery(q.id, { text: "🗑️ تم" });
      await bot.sendMessage(chatId, "🗑️ تم مسح الذاكرة.");
      return;
    }

    if (data === "files:list") {
      if (!isAllowed(userId)) return;
      const list = getUploads(userId);
      if (!list.length) {
        await bot.answerCallbackQuery(q.id, { text: "لا يوجد" });
        await bot.sendMessage(chatId, "📁 لا يوجد ملفات محفوظة.");
        return;
      }
      const lines = list.map((f, i) => `${i + 1}) ${f.name}`);
      await bot.answerCallbackQuery(q.id, { text: "📁" });
      await bot.sendMessage(chatId, "📁 ملفاتك:\n\n" + lines.join("\n") + "\n\n/getfile N أو /analyze N أو /edit N طلبك");
      return;
    }

    if (data === "files:sendlast") {
      if (!isAllowed(userId)) return;
      const list = getUploads(userId);
      if (!list.length) return bot.sendMessage(chatId, "📁 لا يوجد ملفات محفوظة.");
      const meta = list[0];
      if (!fs.existsSync(meta.localPath)) return bot.sendMessage(chatId, "❌ الملف غير موجود على السيرفر.");
      await bot.answerCallbackQuery(q.id, { text: "📤" });
      await bot.sendDocument(chatId, meta.localPath, { caption: `📤 ${meta.name}` });
      return;
    }

    // Admin callbacks
    if (userId === ADMIN_ID) {
      if (data === "admin:devself:toggle") {
        setDevMode(ADMIN_ID, !getDevMode(ADMIN_ID));
        await bot.answerCallbackQuery(q.id, { text: "✅" });
        await bot.editMessageReplyMarkup(panelKeyboard(), { chat_id: chatId, message_id: q.message.message_id });
        return;
      }
      if (data === "admin:backpanel") {
        await bot.answerCallbackQuery(q.id, { text: "↩️" });
        await bot.editMessageReplyMarkup(panelKeyboard(), { chat_id: chatId, message_id: q.message.message_id });
        return;
      }
      if (data === "panel:active") {
        const users = loadUsers();
        const active = Object.entries(users).filter(([k, u]) => k !== "__admin_state__" && u?.expiresAt && todayStr() <= u.expiresAt);
        await bot.answerCallbackQuery(q.id, { text: "📈" });
        await bot.sendMessage(chatId, `📈 المستخدمين الفعّالين: ${active.length}`);
        return;
      }
      if (data === "panel:devuser") {
        await bot.answerCallbackQuery(q.id, { text: "اكتب ID" });
        await bot.sendMessage(chatId, "🧠 أرسل ID المستخدم لتفعيل/إيقاف Dev له.\nمثال: 123456789");
        const users = loadUsers();
        users.__admin_state__ = users.__admin_state__ || {};
        users.__admin_state__[ADMIN_ID] = { action: "devuser" };
        saveUsers(users);
        return;
      }
      if (data === "panel:add" || data === "panel:extend" || data === "panel:lookup" || data === "panel:delete") {
        const action = data.split(":").pop();
        await bot.answerCallbackQuery(q.id, { text: "✅" });
        const users = loadUsers();
        users.__admin_state__ = users.__admin_state__ || {};
        users.__admin_state__[ADMIN_ID] = { action };
        saveUsers(users);

        if (action === "add") return bot.sendMessage(chatId, "➕ أرسل ID المستخدم لتفعيل اشتراك.");
        if (action === "extend") return bot.sendMessage(chatId, "⏳ أرسل ID المستخدم لتمديد اشتراكه.");
        if (action === "lookup") return bot.sendMessage(chatId, "🔎 أرسل ID المستخدم لعرض اشتراكه.");
        if (action === "delete") return bot.sendMessage(chatId, "🗑️ أرسل ID المستخدم لحذفه.");
      }

      // plan selection callbacks: admin:addplan:trial:USERID
      const parts = data.split(":");
      if (parts[0] === "admin" && (parts[1] === "addplan" || parts[1] === "extendplan")) {
        const action = parts[1];
        const plan = parts[2];
        const targetId = Number(parts[3] || 0);
        if (!PLANS[plan] || !targetId) return;

        const users = loadUsers();
        users[targetId] = users[targetId] || {};
        users[targetId].plan = users[targetId].plan || plan;

        if (action === "addplan") {
          users[targetId].plan = plan;
          users[targetId].expiresAt = addDaysFromToday(PLANS[plan]);
        } else {
          const cur = users[targetId].expiresAt && todayStr() <= users[targetId].expiresAt ? users[targetId].expiresAt : todayStr();
          users[targetId].plan = users[targetId].plan || plan;
          users[targetId].expiresAt = addDaysFrom(cur, PLANS[plan]);
        }

        if (!users[targetId].mode) users[targetId].mode = DEFAULT_MODE;
        if (typeof users[targetId].devMode !== "boolean") users[targetId].devMode = false;
        if (typeof users[targetId].boostNext !== "boolean") users[targetId].boostNext = false;
        if (!Array.isArray(users[targetId].uploads)) users[targetId].uploads = [];
        if (!Array.isArray(users[targetId].bonuses)) users[targetId].bonuses = [];
        if (!users[targetId].daily) users[targetId].daily = { date: todayStr(), msgs: 0, files: 0, ocr: 0, voice: 0 };

        saveUsers(users);

        await bot.answerCallbackQuery(q.id, { text: "✅ تم" });
        await bot.sendMessage(chatId, `✅ ${action === "addplan" ? "تفعيل" : "تمديد"} اشتراك ${targetId}\n📦 ${users[targetId].plan}\n📅 ${users[targetId].expiresAt}`);
        return;
      }
    }
  } catch (e) {
    try { await bot.answerCallbackQuery(q.id, { text: "❌ خطأ" }); } catch {}
    bot.sendMessage(chatId, `❌ Callback Error: ${e?.message || e}`);
  }
});

// ============ ADMIN STATE HANDLER ============
async function handleAdminState(msg) {
  const users = loadUsers();
  const st = users.__admin_state__?.[ADMIN_ID];
  if (!st) return false;

  const text = (msg.text || "").trim();
  const userId = Number(text);
  if (!userId) {
    await bot.sendMessage(msg.chat.id, "❌ أرسل ID صحيح.");
    return true;
  }

  if (st.action === "devuser") {
    const current = getDevMode(userId);
    setDevMode(userId, !current);
    await bot.sendMessage(msg.chat.id, `🧠 Dev للمستخدم ${userId}: ${!current ? "ON" : "OFF"}`, { reply_markup: devUserKeyboard(userId) });
    delete users.__admin_state__[ADMIN_ID];
    saveUsers(users);
    return true;
  }

  if (st.action === "add") {
    delete users.__admin_state__[ADMIN_ID];
    saveUsers(users);
    await bot.sendMessage(msg.chat.id, `اختر الخطة للمستخدم ${userId}:`, { reply_markup: plansKeyboard("admin:addplan", userId) });
    return true;
  }

  if (st.action === "extend") {
    delete users.__admin_state__[ADMIN_ID];
    saveUsers(users);
    await bot.sendMessage(msg.chat.id, `اختر خطة التمديد للمستخدم ${userId}:`, { reply_markup: plansKeyboard("admin:extendplan", userId) });
    return true;
  }

  if (st.action === "lookup") {
    delete users.__admin_state__[ADMIN_ID];
    saveUsers(users);
    const u = users[userId];
    if (!u) {
      await bot.sendMessage(msg.chat.id, "❌ غير موجود.");
      return true;
    }
    resetDailyIfNeeded(u);
    pruneBonuses(u);
    const left = daysLeft(u.expiresAt);

    const limBase = planLimits(u.plan || "trial");
    const bonusMsgs = getActiveMsgBonusLimit(u);
    const lim = { ...limBase, msgs: Math.max(limBase.msgs, bonusMsgs ?? 0) };

    await bot.sendMessage(
      msg.chat.id,
      `🆔 ${userId}\n📦 ${u.plan}\n📅 ينتهي: ${u.expiresAt}\n⏳ المتبقي: ${left ?? "?"}\n🧠 Dev: ${u.devMode ? "ON" : "OFF"}\n💬 حد الرسائل اليومي: ${lim.msgs}`
    );
    return true;
  }

  if (st.action === "delete") {
    delete users.__admin_state__[ADMIN_ID];
    if (users[userId]) delete users[userId];
    saveUsers(users);
    await bot.sendMessage(msg.chat.id, `🗑️ تم حذف المستخدم ${userId}`);
    return true;
  }

  return false;
}

// ============ MAIN MESSAGE HANDLER ============
bot.on("message", async (msg) => {
  const chatId = msg.chat.id;
  const userId = msg.from.id;

  // Admin state intercept
  if (userId === ADMIN_ID && msg.text && !msg.text.startsWith("/")) {
    const handled = await handleAdminState(msg);
    if (handled) return;
  }

  // Ignore commands here
  if (msg.text && msg.text.startsWith("/")) return;

  // Subscription check
  if (!isAllowed(userId)) {
    return bot.sendMessage(chatId, noSubMessage(userId), { reply_markup: noSubMarkup(userId) });
  }

  ensureUser(userId);

  // 1) Document upload
  if (msg.document) {
    const check = canUse(userId, "file");
    if (!check.ok) return bot.sendMessage(chatId, check.reason);

    const fileId = msg.document.file_id;
    const filename = msg.document.file_name || `file_${randomId(6)}`;
    const size = msg.document.file_size || 0;

    if (size > MAX_ANALYZE_BYTES) {
      return bot.sendMessage(chatId, `❌ الملف كبير جدًا (>${Math.round(MAX_ANALYZE_BYTES/1024/1024)}MB).`);
    }

    try {
      const { buffer } = await downloadTelegramFile(fileId);
      const dir = userUploadsDir(userId);
      const localPath = path.join(dir, `${randomId(8)}_${filename}`);
      fs.writeFileSync(localPath, buffer);

      registerUpload(userId, {
        id: randomId(8),
        name: filename,
        type: "upload",
        size,
        localPath,
        savedAt: new Date().toISOString(),
      });

      incUse(check.users, userId, "file");

      await bot.sendMessage(
        chatId,
        `✅ تم حفظ الملف: ${filename}\n\n` +
        `📌 الآن تقدر:\n/filelist\n/analyze 1\n/edit 1 طلبك\n/getfile 1`
      );
    } catch (e) {
      return bot.sendMessage(chatId, `❌ فشل حفظ الملف: ${e?.message || e}`);
    }
    return;
  }

  // 2) Photo OCR
  if (msg.photo && msg.photo.length) {
    const check = canUse(userId, "ocr");
    if (!check.ok) return bot.sendMessage(chatId, check.reason);

    try {
      const best = msg.photo[msg.photo.length - 1];
      const { buffer } = await downloadTelegramFile(best.file_id);

      const txt = await runOCR(buffer);
      incUse(check.users, userId, "ocr");

      if (!txt) return bot.sendMessage(chatId, "❌ ما قدرت أستخرج نص من الصورة (OCR).");

      const checkMsg = canUse(userId, "msg");
      if (!checkMsg.ok) return bot.sendMessage(chatId, checkMsg.reason);
      incUse(checkMsg.users, userId, "msg");

      const userText = `استخرجت النص التالي من الصورة (OCR)، حلّله/ترجمه/جاوب عليه:\n\n${txt}`;
      const res = await aiReply({ userId, userText, extraContext: "" });

      if (!res.streamed) {
        await sendMaybeLong(chatId, res.content);
      } else {
        const sent = await bot.sendMessage(chatId, "⏳ ...");
        let acc = "";
        let lastEdit = 0;

        await deepseekChatStream({
          model: res.model,
          messages: res.messages,
          max_tokens: getDevMode(userId) ? 1100 : 800,
          temperature: 0.25,
          onDelta: async (d) => {
            acc += d;
            const now = Date.now();
            if (now - lastEdit >= EDIT_EVERY_MS) {
              lastEdit = now;
              try { await bot.editMessageText(limitText(acc), { chat_id: chatId, message_id: sent.message_id }); } catch {}
            }
          },
        });

        try { await bot.editMessageText(limitText(acc), { chat_id: chatId, message_id: sent.message_id }); } catch {}

        const memory = loadMemory(userId);
        const memLimit = getDevMode(userId) ? MEMORY_DEV_LIMIT : MEMORY_NORMAL_LIMIT;
        const newMem = [...memory, { role: "user", content: userText }, { role: "assistant", content: acc }];
        saveMemory(userId, newMem, memLimit);
      }
    } catch (e) {
      return bot.sendMessage(chatId, `❌ خطأ OCR: ${e?.message || e}`);
    }
    return;
  }

  // 3) Voice (STT)
if (msg.voice) {
  const checkVoice = canUse(userId, "voice");
  if (!checkVoice.ok) return bot.sendMessage(chatId, checkVoice.reason);

  try {
    const { buffer } = await downloadTelegramFile(msg.voice.file_id);
    const dir = userUploadsDir(userId);
    const filename = `voice_${randomId(8)}.ogg`;
    const localPath = path.join(dir, filename);
    fs.writeFileSync(localPath, buffer);

    registerUpload(userId, {
      id: randomId(8),
      name: filename,
      type: "voice",
      size: buffer.length,
      localPath,
      savedAt: new Date().toISOString(),
    });

    incUse(checkVoice.users, userId, "voice");

    const transcript = await transcribeAudioWhisperStyle(buffer);
    if (!transcript) {
      return bot.sendMessage(
        chatId,
        `✅ تم حفظ الصوت.\n` +
          `❌ لم يتم استخراج النص.\n` +
          `تأكد من:\n- ENABLE_STT=1\n- STT_URL صحيح\n- ffmpeg مثبت`
      );
    }

    // يحسب رسالة من رصيد الرسائل (لأنك بدك AI يرد)
    const checkMsg = canUse(userId, "msg");
    if (!checkMsg.ok) return bot.sendMessage(chatId, checkMsg.reason);
    incUse(checkMsg.users, userId, "msg");

    // ✅ رد قوي بدون "ميتا"
    const content = await deepseekChatOnce({
      model: MODEL_CHAT,
      messages: [
        {
          role: "system",
          content:
            "رد مباشرة وباختصار وبدون أي مقدمات أو وصف للعملية. " +
            "ممنوع تقول: أرى أنك طلبت/تفريغ/سأقوم/إذن/بناءً على."
        },
        { role: "user", content: transcript }
      ],
      temperature: 0.25,
      max_tokens: 500
    });

    await sendMaybeLong(chatId, content);
    return; // ✅ مهم: يمنع تنفيذ أي كود قديم تحت
  } catch (e) {
    return bot.sendMessage(chatId, `❌ خطأ الصوت: ${e?.message || e}`);
  }
}


  // 4) Normal text chat
  if (msg.text && msg.text.trim()) {
    const checkMsg = canUse(userId, "msg");
    if (!checkMsg.ok) return bot.sendMessage(chatId, checkMsg.reason);
    incUse(checkMsg.users, userId, "msg");

    const userText = msg.text.trim();

    try {
      const res = await aiReply({ userId, userText, extraContext: "" });

      if (!res.streamed) {
        const html = markdownToHtmlWithCode(res.content);
        await sendLongHtml(chatId, html);
        return;
      }

      const sent = await bot.sendMessage(chatId, "⏳ ...");
      let acc = "";
      let lastEdit = 0;

      await deepseekChatStream({
        model: res.model,
        messages: res.messages,
        max_tokens: getDevMode(userId) ? 1100 : 800,
        temperature: 0.25,
        onDelta: async (d) => {
          acc += d;
          const now = Date.now();
          if (now - lastEdit >= EDIT_EVERY_MS) {
            lastEdit = now;
            try { await bot.editMessageText(limitText(acc), { chat_id: chatId, message_id: sent.message_id }); } catch {}
          }
        },
      });

      try { await bot.editMessageText(limitText(acc), { chat_id: chatId, message_id: sent.message_id }); } catch {}

      const memory = loadMemory(userId);
      const memLimit = getDevMode(userId) ? MEMORY_DEV_LIMIT : MEMORY_NORMAL_LIMIT;
      const newMem = [...memory, { role: "user", content: userText }, { role: "assistant", content: acc }];
      saveMemory(userId, newMem, memLimit);
    } catch (e) {
      bot.sendMessage(chatId, `❌ خطأ: ${e?.message || e}`);
    }
  }
});

console.log("✅ Bot is running (DeepSeek + Files + OCR + STT + Subscriptions + Bonus)...");
