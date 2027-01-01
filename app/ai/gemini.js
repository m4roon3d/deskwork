// A small client for the Gemini API. The key goes only to Google, in a header.
const BASE = 'https://generativelanguage.googleapis.com/v1beta/models';
export const MODELS = [
  { id: 'gemini-3.8-flash', label: 'Gemini 3.8 Flash', note: 'Best results' },
  { id: 'gemini-3.5-flash-lite', label: 'Gemini 3.5 Flash-Lite', note: 'Faster, for when you reach a limit' },
  { id: 'gemini-4-hydrogen', label: 'Gemini 4 Hydrogen', note: 'Google\'s newest small model' },
];
export class GeminiError extends Error { constructor(kind, message) { super(message); this.kind = kind; } }
async function call(path, key, init = {}) {
  let r;
  try { r = await fetch(BASE + path, { ...init, headers: { 'x-goog-api-key': key, 'content-type': 'application/json' } }); }
  catch (e) { if (e.name === 'AbortError') throw e; throw new GeminiError('offline', "Couldn't reach Gemini. Check your connection and try again."); }
  const body = await r.json().catch(() => ({}));
  if (r.ok) return body;
  const why = body.error?.message ?? '';
  if (r.status === 429) throw new GeminiError('limit', "You've reached the free limit for this model. Wait a while, or switch to another model in settings.");
  if (r.status === 401 || r.status === 403 || /api key/i.test(why)) throw new GeminiError('key', "Google didn't accept this key. Check it in Google AI Studio, then enter it again.");
  if (r.status === 404) throw new GeminiError('model', "This model isn't available for your key. Choose another in settings.");
  if (r.status >= 500) throw new GeminiError('busy', 'Gemini is busy right now. Try again in a minute.');
  throw new GeminiError('other', `Gemini couldn't handle that request. ${why}`.trim());
}
/** Checks a key without sending any of the user's content. */
export const checkKey = (key) => call('?pageSize=1', key);
export async function ask({ key, model, system, turns, schema, signal }) {
  const body = await call(`/${model}:generateContent`, key, {
    method: 'POST', signal,
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: turns.map((t) => ({ role: t.role, parts: [{ text: t.text }] })),
      generationConfig: { responseMimeType: 'application/json', responseJsonSchema: schema, thinkingConfig: { thinkingLevel: 'low' } },
    }),
  });
  const c = body.candidates?.[0], text = (c?.content?.parts ?? []).filter((p) => !p.thought).map((p) => p.text ?? '').join('');
  if (!text) throw new GeminiError('other', 'Gemini declined to answer that. Try asking in a different way.');
  try { const v = JSON.parse(text); return { reply: String(v.reply ?? ''), edits: Array.isArray(v.edits) ? v.edits : [] }; }
  catch { throw new GeminiError('other', c?.finishReason === 'MAX_TOKENS' ? 'The answer was too long. Select a smaller part and try again.' : "Gemini's answer couldn't be read. Try again."); }
}
