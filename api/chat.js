// Серверная часть беседы с ИИ для «Личной сводки следователя».
// Работает на Vercel. Ключ ИИ хранится только в настройках Vercel
// (ANTHROPIC_API_KEY) и никогда не попадает в приложение или в репозиторий.
// Доступ закрыт паролем APP_PASSWORD, который владелец вводит в приложении один раз.
import Anthropic from "@anthropic-ai/sdk";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { createHash, timingSafeEqual } from "node:crypto";

const MODEL = "claude-opus-5-5";
const ORIGINS = (process.env.ALLOWED_ORIGINS || "https://7kuandyk-ctrl.github.io")
  .split(",").map((s) => s.trim()).filter(Boolean);
const client = new Anthropic(); // читает ANTHROPIC_API_KEY из настроек Vercel

const GROUPS = { president: "Глава государства", laws: "Законы и НПА", afm: "АФМ", reg: "Финрегуляторы" };

const RULES = `Ты — личный помощник следователя Агентства Республики Казахстан по финансовому мониторингу (АФМ) внутри приложения «Личная сводка следователя».
Отвечай по-русски (если спросят по-казахски — по-казахски), коротко и по делу: сначала суть в 1–3 предложениях, затем при необходимости список. Без воды и без повторения вопроса.
Темы: законодательство РК (УПК, УК, закон о ПОД/ФТ и др.), выступления и поручения главы государства, работа АФМ и финрегуляторов, тактика и порядок следственных действий, финансовые расследования, а также любые общие вопросы владельца.
Опирайся на материалы сводки и памятки ниже. Когда ссылаешься на норму, называй статью. Если не уверен или норма могла измениться — прямо скажи об этом и посоветуй сверить с актуальной редакцией на adilet.zan.kz. Не выдумывай номера статей, даты и цитаты.
Если включён веб-поиск — предпочитай официальные источники: adilet.zan.kz, akorda.kz, gov.kz, afm.gov.kz, nationalbank.kz, primeminister.kz.
Конфиденциальность: ты — внешний сервис. Если пользователь начинает сообщать сведения из материалов конкретного уголовного дела (ФИО участников, номера дел, содержание протоколов, сведения, составляющие тайну следствия — ст. 201 УПК РК), мягко остановись, не анализируй эти сведения и предложи переформулировать вопрос обезличенно.
Ответы будут прочитаны с экрана телефона или озвучены голосом: не используй таблицы и заголовки, только короткие абзацы, **жирный** для главного и простые списки.`;

let CTX = null;
function context() {
  if (CTX) return CTX;
  const read = (f) => {
    try { return JSON.parse(readFileSync(join(process.cwd(), "data", f), "utf8")); } catch { return []; }
  };
  const items = read("items.json").slice(0, 120);
  const guides = read("guides.json");
  const it = items.map((i) => [
    `■ ${i.date} · ${GROUPS[i.group] || i.group} · ${i.title}`,
    i.summary && `Кратко: ${i.summary}`,
    i.message && `Главный посыл: ${i.message}`,
    i.why && `Почему важно для АФМ: ${i.why}`,
    (i.points || []).length && `Идеи: ${i.points.join("; ")}`,
    (i.quotes || []).filter((q) => q && q.text).slice(0, 2).map((q) => `Цитата: «${q.text}»${q.who ? " — " + q.who : ""}`).join("\n"),
    i.url && `Источник: ${i.source || ""} ${i.url}`,
  ].filter(Boolean).join("\n")).join("\n\n");
  const gu = guides.map((g) => [
    `■ Памятка: ${g.title}${g.arts ? " (" + g.arts + ")" : ""}`,
    g.when && `Когда: ${g.when}`,
    ...(g.sections || []).map((s) => `${s.h}:\n- ${(s.items || []).join("\n- ")}`),
  ].filter(Boolean).join("\n")).join("\n\n");
  CTX = `МАТЕРИАЛЫ СВОДКИ (новые сверху):\n\n${it || "пока нет"}\n\nПАМЯТКИ ПО СЛЕДСТВЕННЫМ ДЕЙСТВИЯМ (УПК РК):\n\n${gu || "пока нет"}`;
  return CTX;
}

const sha = (s) => createHash("sha256").update(String(s)).digest();
function authorized(req) {
  const pass = process.env.APP_PASSWORD;
  if (!pass) return false;
  return timingSafeEqual(sha(req.headers.get("x-app-key") || ""), sha(pass));
}

function cors(req) {
  const o = req.headers.get("origin") || "";
  const h = { "Access-Control-Allow-Methods": "POST, OPTIONS", "Access-Control-Allow-Headers": "content-type, x-app-key", "Access-Control-Max-Age": "86400", Vary: "Origin" };
  if (ORIGINS.includes(o)) h["Access-Control-Allow-Origin"] = o;
  return h;
}
const json = (req, status, body) => new Response(JSON.stringify(body), { status, headers: { ...cors(req), "content-type": "application/json; charset=utf-8" } });

function cleanHistory(raw) {
  if (!Array.isArray(raw)) return null;
  const msgs = raw.slice(-16)
    .filter((m) => m && (m.role === "user" || m.role === "assistant") && typeof m.content === "string" && m.content.trim())
    .map((m) => ({ role: m.role, content: m.content.slice(0, 8000) }));
  while (msgs.length && msgs[0].role !== "user") msgs.shift();
  // соседние сообщения одной роли склеиваем
  const out = [];
  for (const m of msgs) {
    if (out.length && out[out.length - 1].role === m.role) out[out.length - 1].content += "\n\n" + m.content;
    else out.push({ ...m });
  }
  if (!out.length || out[out.length - 1].role !== "user") return null;
  return out;
}

export function OPTIONS(req) {
  return new Response(null, { status: 204, headers: cors(req) });
}

export async function POST(req) {
  if (!process.env.APP_PASSWORD || !process.env.ANTHROPIC_API_KEY) return json(req, 503, { error: "not_configured" });
  if (!authorized(req)) return json(req, 401, { error: "bad_password" });
  let body;
  try { body = await req.json(); } catch { return json(req, 400, { error: "bad_request" }); }
  if (body && body.ping) return json(req, 200, { ok: true, model: MODEL });
  const messages = cleanHistory(body && body.messages);
  if (!messages) return json(req, 400, { error: "bad_request" });
  const web = !!body.web;

  const today = new Date().toLocaleDateString("ru-RU", { timeZone: "Asia/Almaty", day: "numeric", month: "long", year: "numeric", weekday: "long" });
  const system = [
    { type: "text", text: RULES },
    { type: "text", text: context(), cache_control: { type: "ephemeral" } }, // большой неизменный контекст кэшируется
    { type: "text", text: `Сегодня ${today} (Астана). Веб-поиск ${web ? "включён" : "выключен: отвечай по материалам и своим знаниям, предупреди, если нужны свежие данные"}.` },
  ];
  const tools = web ? [{ type: "web_search_20260318", name: "web_search", max_uses: 4, user_location: { type: "approximate", country: "KZ", timezone: "Asia/Almaty" } }] : undefined;

  const enc = new TextEncoder();
  const signal = req.signal;
  const stream = new ReadableStream({
    async start(ctrl) {
      const send = (o) => { try { ctrl.enqueue(enc.encode(JSON.stringify(o) + "\n")); } catch {} };
      const sources = new Map();
      let convo = messages;
      try {
        for (let step = 0; step < 4; step++) {
          const s = client.beta.messages.stream({
            model: MODEL,
            max_tokens: 8000,
            betas: ["server-side-fallback-2026-07-01"],
            fallbacks: "default", // при отказе модели запрос сам повторяется на запасной
            output_config: { effort: "medium" },
            system,
            messages: convo,
            ...(tools ? { tools } : {}),
          }, { signal });
          for await (const ev of s) {
            if (ev.type === "content_block_delta" && ev.delta.type === "text_delta") send({ t: ev.delta.text });
            else if (ev.type === "content_block_start") {
              const b = ev.content_block;
              if (b.type === "server_tool_use" && b.name === "web_search") send({ s: "search" });
              else if (b.type === "fallback") send({ reset: true });
            }
          }
          const msg = await s.finalMessage();
          for (const b of msg.content) {
            if (b.type === "web_search_tool_result" && Array.isArray(b.content)) for (const r of b.content) if (r.url) sources.set(r.url, r.title || r.url);
            if (b.type === "text" && Array.isArray(b.citations)) for (const c of b.citations) if (c.url) sources.set(c.url, c.title || c.url);
          }
          if (msg.stop_reason === "refusal") { send({ err: "refusal" }); break; }
          if (msg.stop_reason === "max_tokens") send({ t: "\n\n…(ответ обрезан, спросите «продолжи»)" });
          if (msg.stop_reason !== "pause_turn") break;
          convo = [...convo, { role: "assistant", content: msg.content }];
        }
        if (sources.size) send({ src: [...sources].slice(0, 8).map(([url, title]) => ({ url, title })) });
        send({ done: true });
      } catch (e) {
        let code = "server";
        if (e instanceof Anthropic.APIUserAbortError) code = "abort";
        else if (e instanceof Anthropic.AuthenticationError) code = "key";
        else if (e instanceof Anthropic.RateLimitError) code = "rate_limited";
        else if (e instanceof Anthropic.BadRequestError) code = "bad_request";
        else if (e instanceof Anthropic.APIError && e.status === 529) code = "overloaded";
        else if (e instanceof Anthropic.APIConnectionError) code = "network";
        if (code !== "abort") console.error("chat error", e && e.status, e && e.message);
        send({ err: code });
      } finally {
        try { ctrl.close(); } catch {}
      }
    },
  });
  return new Response(stream, {
    headers: { ...cors(req), "content-type": "application/x-ndjson; charset=utf-8", "cache-control": "no-store", "x-accel-buffering": "no" },
  });
}
