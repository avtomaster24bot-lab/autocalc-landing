// AutoCalc Expert — необязательный ИИ-помощник для веб-версии.
// Ключи хранятся только в секретах Supabase Edge Functions:
//   AGNES_API_KEY — разбор текста (agnes-2.5-flash)
//   GROQ_API_KEY  — распознавание аудио (Whisper large-v3-turbo) и разбор текста (Llama), если нет Agnes
// Без ключей функция отвечает {"ai":false,"stt":false}, и сайт работает на локальном разборе.
const ALLOWED = [/^https:\/\/avtomaster24bot-lab\.github\.io$/, /^http:\/\/localhost(:\d+)?$/, /^http:\/\/127\.0\.0\.1(:\d+)?$/];

const PROMPT = `Ты — парсер для СТО. Тебе дают текст диктовки мастера-приёмщика.
Извлеки позиции и верни ТОЛЬКО JSON-массив без пояснений.
Правила:
- Работа (услуга) — действие: замена, ремонт, диагностика, регулировка, балансировка и т.д.
- Запчасть — физический товар (детали, расходники, масло, фильтры).
- «сама», «сами», «сам» перед названием товара = ЗАПЧАСТЬ (part_name), не работа.
- Пары работа+запчасть, идущие подряд, объединяй в ОДНУ строку.
- Нет запчасти — part_name="", part_price=0. Цена не названа — 0. Количество по умолчанию 1.
- Цены словами: «пять тысяч»→5000, «полторы»→1500, «тридцать семь тысяч»→37000.
- part_qty — количество штук (1–100), никогда не цена.
Формат: {"work_name":"...","work_price":число,"part_name":"...","part_price":число,"part_qty":число}
Пример: "замена фары пять тысяч сама фара пятнадцать тысяч замена масла полторы тысячи масло 5W30 три тысячи" →
[{"work_name":"Замена фары","work_price":5000,"part_name":"Фара","part_price":15000,"part_qty":1},{"work_name":"Замена масла","work_price":1500,"part_name":"Масло 5W30","part_price":3000,"part_qty":1}]
Текст: `;

function cors(origin: string | null) {
  const ok = origin && ALLOWED.some((r) => r.test(origin));
  return {
    "Access-Control-Allow-Origin": ok ? origin! : "https://avtomaster24bot-lab.github.io",
    "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
    "Access-Control-Allow-Headers": "content-type",
    "Vary": "Origin",
  };
}
function json(body: unknown, status: number, h: Record<string, string>) {
  return new Response(JSON.stringify(body), { status, headers: { ...h, "Content-Type": "application/json; charset=utf-8" } });
}

async function chat(text: string): Promise<unknown[]> {
  const agnes = Deno.env.get("AGNES_API_KEY");
  const groq = Deno.env.get("GROQ_API_KEY");
  const url = agnes ? "https://apihub.agnes-ai.com/v1/chat/completions" : "https://api.groq.com/openai/v1/chat/completions";
  const model = agnes ? "agnes-2.5-flash" : "llama-3.3-70b-versatile";
  const r = await fetch(url, {
    method: "POST",
    headers: { "Authorization": `Bearer ${agnes || groq}`, "Content-Type": "application/json" },
    body: JSON.stringify({ model, temperature: 0.1, max_tokens: 1500, messages: [{ role: "user", content: PROMPT + text + "\nВерни ТОЛЬКО JSON-массив." }] }),
  });
  if (!r.ok) throw new Error(`llm ${r.status}`);
  const j = await r.json();
  let raw: string = j?.choices?.[0]?.message?.content ?? "";
  raw = raw.replace(/```json|```/g, "").trim();
  const s = raw.indexOf("["), e = raw.lastIndexOf("]");
  const rows = JSON.parse(raw.slice(s, e + 1));
  if (!Array.isArray(rows)) throw new Error("not array");
  return rows.map((x: Record<string, unknown>) => {
    let q = Number(x.part_qty) || 1;
    if (q > 100) q = 1;
    return {
      work_name: String(x.work_name ?? ""), work_price: Number(x.work_price) || 0,
      part_name: String(x.part_name ?? ""), part_price: Number(x.part_price) || 0, part_qty: q,
    };
  });
}

async function transcribe(file: File): Promise<string> {
  const groq = Deno.env.get("GROQ_API_KEY");
  const fd = new FormData();
  fd.append("file", file, file.name || "voice.webm");
  fd.append("model", "whisper-large-v3-turbo");
  fd.append("language", "ru");
  fd.append("response_format", "json");
  const r = await fetch("https://api.groq.com/openai/v1/audio/transcriptions", { method: "POST", headers: { "Authorization": `Bearer ${groq}` }, body: fd });
  if (!r.ok) throw new Error(`stt ${r.status}`);
  const j = await r.json();
  return String(j.text ?? "").trim();
}

Deno.serve(async (req: Request) => {
  const origin = req.headers.get("origin");
  const h = cors(origin);
  if (req.method === "OPTIONS") return new Response("ok", { headers: h });
  const ai = !!(Deno.env.get("AGNES_API_KEY") || Deno.env.get("GROQ_API_KEY"));
  const stt = !!Deno.env.get("GROQ_API_KEY");
  if (req.method === "GET") return json({ ok: true, ai, stt, provider: Deno.env.get("AGNES_API_KEY") ? "agnes" : (stt ? "groq" : null) }, 200, h);
  if (origin && !ALLOWED.some((r) => r.test(origin))) return json({ error: "forbidden" }, 403, h);
  const action = new URL(req.url).searchParams.get("action");
  try {
    if (action === "parse") {
      if (!ai) return json({ error: "ai_disabled" }, 503, h);
      const { text } = await req.json();
      if (!text || String(text).length > 4000) return json({ error: "bad_text" }, 400, h);
      return json({ rows: await chat(String(text)) }, 200, h);
    }
    if (action === "transcribe") {
      if (!stt) return json({ error: "stt_disabled" }, 503, h);
      const form = await req.formData();
      const f = form.get("file");
      if (!(f instanceof File) || f.size > 15 * 1024 * 1024) return json({ error: "bad_file" }, 400, h);
      return json({ text: await transcribe(f) }, 200, h);
    }
    return json({ error: "unknown_action" }, 400, h);
  } catch (e) {
    return json({ error: String((e as Error).message || e) }, 502, h);
  }
});
