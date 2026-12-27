// Вход друзей по имени, фамилии и личному коду и отметки «кто открыл новость».
// Работает на Vercel, данные лежат в базе Redis (Upstash), подключённой к проекту.
// Коды и ключи входа хранятся только в виде отпечатков (sha256): прочитать их из базы нельзя.
// Имена и отметки отдаются только владельцу, по паролю APP_PASSWORD.
import { createHash, randomBytes, randomInt, timingSafeEqual } from "node:crypto";

const env = process.env;
const DB = () => ({ url: env.KV_REST_API_URL || env.UPSTASH_REDIS_REST_URL, token: env.KV_REST_API_TOKEN || env.UPSTASH_REDIS_REST_TOKEN });
const ORIGINS = (env.ALLOWED_ORIGINS || "https://7kuandyk-ctrl.github.io").split(",").map((s) => s.trim()).filter(Boolean);
const P = "svd:"; // приставка всех ключей
const PEOPLE = P + "people";
const MAX_PEOPLE = 100;
const MAX_VIEWS = 2000; // отметок на человека
const TOKEN_DAYS = 400;
const ABC = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"; // без похожих 0/O, 1/I/L

const hex = (s) => createHash("sha256").update(String(s)).digest("hex");
const same = (a, b) => timingSafeEqual(createHash("sha256").update(String(a)).digest(), createHash("sha256").update(String(b)).digest());

async function redis(...cmds) {
  const { url, token } = DB();
  const r = await fetch(url.replace(/\/+$/, "") + "/pipeline", {
    method: "POST", headers: { authorization: `Bearer ${token}`, "content-type": "application/json" }, body: JSON.stringify(cmds),
  });
  if (!r.ok) throw new Error("db " + r.status);
  return (await r.json()).map((x) => { if (x.error) throw new Error("db " + x.error); return x.result; });
}

function cors(req) {
  const o = req.headers.get("origin") || "";
  const h = { "Access-Control-Allow-Methods": "POST, OPTIONS", "Access-Control-Allow-Headers": "content-type, x-app-key, x-friend", "Access-Control-Max-Age": "86400", Vary: "Origin" };
  if (ORIGINS.includes(o)) h["Access-Control-Allow-Origin"] = o;
  return h;
}
const json = (req, status, body) => new Response(JSON.stringify(body), { status, headers: { ...cors(req), "content-type": "application/json; charset=utf-8", "cache-control": "no-store" } });

// не больше max неудачных попыток за 15 минут с одного адреса
const ipKey = (req, kind) => P + "try:" + kind + ":" + hex(req.headers.get("x-real-ip") || (req.headers.get("x-forwarded-for") || "").split(",")[0].trim() || "-").slice(0, 24);
const blocked = async (key, max) => Number((await redis(["GET", key]))[0] || 0) >= max;
const miss = (key) => redis(["INCR", key], ["EXPIRE", key, 900]);

const cleanName = (s) => String(s ?? "").normalize("NFC").replace(/\s+/g, " ").trim();
const okName = (s) => /^\p{L}[\p{L}\p{M}'’ -]{0,39}$/u.test(s);
const norm = (s) => s.toLowerCase().replace(/ё/g, "е");
const cleanCode = (s) => String(s ?? "").toUpperCase().replace(/[^A-Z0-9]/g, "");
const makeCode = () => Array.from({ length: 10 }, () => ABC[randomInt(ABC.length)]).join("");
const okId = (s) => typeof s === "string" && /^[\w-]{1,100}$/.test(s);

const getPerson = async (id) => { const [r] = await redis(["HGET", PEOPLE, id]); return r ? JSON.parse(r) : null; };
const putPerson = (p) => ["HSET", PEOPLE, p.id, JSON.stringify(p)];

// снять с человека код и все входы на его телефонах
async function cutOff(p) {
  const tk = P + "tokens:" + p.id;
  const [list] = await redis(["SMEMBERS", tk]);
  await redis(["DEL", tk, ...(p.code ? [P + "code:" + p.code] : []), ...(list || []).map((t) => P + "token:" + t)]);
}

async function friend(req) {
  const t = req.headers.get("x-friend") || "";
  if (!/^[\w-]{20,80}$/.test(t)) return null;
  const h = hex(t);
  const [id] = await redis(["GET", P + "token:" + h]);
  if (!id) return null;
  const p = await getPerson(id);
  return p && p.first ? { p, h } : null;
}

const FRIEND = {
  async login(req, b) {
    const key = ipKey(req, "code");
    if (await blocked(key, 10)) return json(req, 429, { error: "too_many" });
    const first = cleanName(b.first), last = cleanName(b.last), code = cleanCode(b.code);
    if (!okName(first) || !okName(last)) return json(req, 400, { error: "bad_name" });
    const ch = hex(code);
    const [id] = code.length === 10 ? await redis(["GET", P + "code:" + ch]) : [null];
    const p = id && (await getPerson(id));
    if (!p) { await miss(key); return json(req, 401, { error: "bad_code" }); }
    // код закрепляется за первым вошедшим: переслать его другому человеку не выйдет
    if (p.first && (norm(p.first) !== norm(first) || norm(p.last) !== norm(last))) { await miss(key); return json(req, 409, { error: "other_name" }); }
    if (!p.first) { p.first = first; p.last = last; p.joined = Date.now(); }
    p.last_at = Date.now();
    const token = randomBytes(24).toString("base64url"), th = hex(token);
    await redis(putPerson(p), ["SET", P + "token:" + th, p.id, "EX", TOKEN_DAYS * 86400], ["SADD", P + "tokens:" + p.id, th]);
    return json(req, 200, { token, first: p.first, last: p.last });
  },
  async view(req, b) {
    const f = await friend(req);
    if (!f) return json(req, 401, { error: "signed_out" });
    const ids = Array.isArray(b.ids) ? [...new Set(b.ids.filter(okId))].slice(0, 100) : [];
    if (!ids.length) return json(req, 200, { ok: true });
    const k = P + "views:" + f.p.id, now = Date.now();
    const [n] = await redis(["HLEN", k]);
    if (n + ids.length > MAX_VIEWS) return json(req, 200, { ok: true });
    f.p.last_at = now;
    await redis(...ids.map((i) => ["HSETNX", k, i, now]), putPerson(f.p));
    return json(req, 200, { ok: true });
  },
  async logout(req) {
    const f = await friend(req);
    if (f) await redis(["DEL", P + "token:" + f.h], ["SREM", P + "tokens:" + f.p.id, f.h]);
    return json(req, 200, { ok: true });
  },
};

const pub = (p) => ({ id: p.id, label: p.label, first: p.first || "", last: p.last || "", joined: p.joined || 0, last_at: p.last_at || 0, off: !p.code });
async function issue(p) {
  let code = makeCode();
  p.code = hex(code);
  await redis(putPerson(p), ["SET", P + "code:" + p.code, p.id]);
  return code;
}
const OWNER = {
  async list(req) {
    const [raw] = await redis(["HVALS", PEOPLE]);
    const ps = (raw || []).map((x) => JSON.parse(x)).sort((a, b) => a.created - b.created);
    const vs = ps.length ? await redis(...ps.map((p) => ["HGETALL", P + "views:" + p.id])) : [];
    return json(req, 200, { people: ps.map((p, i) => {
      const v = {}, a = vs[i] || [];
      if (Array.isArray(a)) for (let k = 0; k < a.length; k += 2) v[a[k]] = Number(a[k + 1]); else for (const k in a) v[k] = Number(a[k]);
      return { ...pub(p), views: v };
    }) });
  },
  async invite(req, b) {
    const label = cleanName(b.label).slice(0, 40);
    const [n] = await redis(["HLEN", PEOPLE]);
    if (n >= MAX_PEOPLE) return json(req, 409, { error: "full" });
    const p = { id: randomBytes(6).toString("hex"), label, created: Date.now() };
    return json(req, 200, { person: pub(p), code: await issue(p) });
  },
  async recode(req, b) {
    const p = okId(b.id) && (await getPerson(b.id));
    if (!p) return json(req, 404, { error: "not_found" });
    await cutOff(p);
    return json(req, 200, { person: pub(p), code: await issue(p) });
  },
  async disable(req, b) {
    const p = okId(b.id) && (await getPerson(b.id));
    if (!p) return json(req, 404, { error: "not_found" });
    await cutOff(p); delete p.code;
    await redis(putPerson(p));
    return json(req, 200, { ok: true });
  },
  async remove(req, b) {
    const p = okId(b.id) && (await getPerson(b.id));
    if (p) { await cutOff(p); await redis(["HDEL", PEOPLE, p.id], ["DEL", P + "views:" + p.id]); }
    return json(req, 200, { ok: true });
  },
};

export function OPTIONS(req) { return new Response(null, { status: 204, headers: cors(req) }); }

export async function POST(req) {
  const { url, token } = DB();
  if (!url || !token || !env.APP_PASSWORD) return json(req, 503, { error: "not_configured" });
  let b;
  try { b = await req.json(); } catch { return json(req, 400, { error: "bad_request" }); }
  const a = b && typeof b.action === "string" ? b.action : "";
  try {
    if (Object.hasOwn(FRIEND, a)) return await FRIEND[a](req, b);
    if (!Object.hasOwn(OWNER, a)) return json(req, 400, { error: "bad_request" });
    const key = ipKey(req, "owner");
    if (await blocked(key, 15)) return json(req, 429, { error: "too_many" });
    if (!same(req.headers.get("x-app-key") || "", env.APP_PASSWORD)) { await miss(key); return json(req, 401, { error: "bad_password" }); }
    return await OWNER[a](req, b);
  } catch (e) {
    console.error("people error", e && e.message);
    return json(req, 500, { error: "server" });
  }
}
