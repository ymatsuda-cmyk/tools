// src/summary.js — 要約の形（URL指定AI・Claude.ai・貼り付けた要約テキストで共通）
//
// {
//   cardSummary: "一覧用 100字程度",
//   summary: "サマリ（会議の目的と結論を3〜5文）",
//   agenda: [{ topic, t, outcome, points: [{ text, t }] }],   // 論点別
//   decisions: [{ text, t }],
//   todos: [{ text, owner, due }],
//   topics: ["未解決の論点"],
//   deal: { … },                 // 要約の種類「商談」を選んだときだけ（形は deal.js）
//   model: "要約したAI", at: 要約した時刻(ms)
// }
// t は文字起こしの時刻（"m:ss" か "h:mm:ss"）。分からなければ ""。
import { streamChat } from './llm-client.js'
import { loadSettings, connectionOf } from './llm-settings.js'
import { newTodoKey } from './todos.js'
import { DEAL_PROMPT, normalizeDeal } from './deal.js'

export const SUMMARY_PROMPT = `あなたは会議の文字起こしを要約するアシスタントです。
文字起こしの各行の先頭にある [m:ss] は、その発言の時刻です。
必ず次のJSON形式だけで回答してください。前後に説明文やコードフェンスを付けないこと。

{
  "cardSummary": "一覧に表示する100字程度の要約",
  "summary": "会議の目的と結論を3〜5文で",
  "agenda": [
    {
      "topic": "議題（論点）の見出し",
      "label": "マインドマップ用：議題を10字以内で",
      "t": "その議題が始まった時刻 m:ss",
      "outcome": "その議題の結論。結論が出ていなければ「継続検討」など",
      "outcomeLabel": "マインドマップ用：結論を15字以内で",
      "points": [{ "text": "話された経緯・論拠を1件1文で", "label": "マインドマップ用：要点の見出しを8字以内で", "facts": ["マインドマップ用：要点の事実を15字以内で（1〜3個）"], "t": "その発言の時刻 m:ss" }]
    }
  ],
  "decisions": [{ "text": "決定事項", "label": "マインドマップ用：15字以内で", "t": "決まった時刻 m:ss" }],
  "todos": [{ "text": "やること", "label": "マインドマップ用：12字以内で", "owner": "担当（分からなければ空）", "due": "期限（分からなければ空）" }],
  "topics": ["未解決の論点や気になる点"]
}

agenda は必ず1つ以上、議題ごとに分けて出してください。
t は文字起こしにある時刻をそのまま使い、分からなければ "" にしてください。
decisions / todos / topics は該当が無ければ空配列で構いません。
label・outcomeLabel・facts はマインドマップに出す短い言葉です。体言止めにし、数値と固有名詞は残し、text や outcome に書いたことだけを縮めてください（新しいことを書き足さない。担当者名は入れない）。
日本語で出力してください。`

export function fmtT(sec) {
  if (sec == null || !isFinite(sec)) return ''
  const s = Math.max(0, Math.floor(sec))
  const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), r = s % 60
  return h ? `${h}:${String(m).padStart(2, '0')}:${String(r).padStart(2, '0')}` : `${m}:${String(r).padStart(2, '0')}`
}

export function parseT(t) {
  const m = String(t || '').trim().match(/^(?:(\d+):)?(\d{1,2}):(\d{2})$/)
  if (!m) return null
  return (Number(m[1] || 0) * 3600) + Number(m[2]) * 60 + Number(m[3])
}

/** 文字起こし（segments）→ AI に渡すテキスト */
export function transcriptText(segments) {
  return (segments || []).map((x) => (x.t != null ? `[${fmtT(x.t)}] ` : '') + x.s).join('\n')
}

/** 貼り付けた原文 → segments。行頭の [00:01:12] / 00:01:12 / 1:12 を時刻として読む */
export function segmentsFromText(text) {
  return String(text || '').replace(/\r\n?/g, '\n').split('\n').map((line) => line.trim()).filter(Boolean).map((line) => {
    const m = line.match(/^\[?((?:\d+:)?\d{1,2}:\d{2})\]?\s*(.*)$/)
    if (m && m[2]) return { t: parseT(m[1]), s: m[2] }
    return { t: null, s: line }
  })
}

const str = (v) => (v == null ? '' : String(v)).trim()
const item = (v) => (typeof v === 'string' ? { text: str(v), t: '' } : { text: str(v?.text), t: str(v?.t), ...short(v) })
/** マインドマップ用の短い言葉（label・facts）。無いものは付けない（古い要約と同じ形のまま） */
const facts = (v) => (Array.isArray(v) ? v.map(str).filter(Boolean).slice(0, 4) : [])
function short(v) {
  const o = {}
  if (str(v?.label)) o.label = str(v.label)
  if (facts(v?.facts).length) o.facts = facts(v.facts)
  return o
}

/** AI の出力や summary-text.js の結果を、表示用の形にそろえる */
export function normalizeSummary(raw, model) {
  const r = raw || {}
  const agenda = (Array.isArray(r.agenda) ? r.agenda : []).map((a) => ({
    topic: str(a?.topic) || '（議題）',
    ...(str(a?.label) ? { label: str(a.label) } : {}),
    t: str(a?.t),
    outcome: str(a?.outcome),
    ...(str(a?.outcomeLabel) ? { outcomeLabel: str(a.outcomeLabel) } : {}),
    points: (Array.isArray(a?.points) ? a.points : []).map(item).filter((p) => p.text),
  }))
  const deal = r.deal ? normalizeDeal(r.deal, model || r.model) : null
  return {
    cardSummary: str(r.cardSummary),
    summary: str(r.summary) || str(r.cardSummary),
    agenda,
    decisions: (Array.isArray(r.decisions) ? r.decisions : []).map(item).filter((d) => d.text),
    todos: (Array.isArray(r.todos) ? r.todos : []).map((t) => (typeof t === 'string'
      ? { id: newTodoKey(), text: str(t), owner: '', due: '' }
      : { id: str(t?.id) || newTodoKey(), text: str(t?.text), ...(str(t?.label) ? { label: str(t.label) } : {}), owner: str(t?.owner), due: str(t?.due) })).filter((t) => t.text),
    topics: (Array.isArray(r.topics) ? r.topics : []).map(str).filter(Boolean),
    ...(deal ? { deal } : {}),
    model: str(model || r.model) || '—',
    at: Number(r.at) || Date.now(),
  }
}

export function extractJson(text) {
  const t = String(text || '').trim()
  const a = t.indexOf('{'), b = t.lastIndexOf('}')
  if (a < 0 || b < 0) throw new Error('AI の応答から要約を読み取れませんでした。')
  return JSON.parse(t.slice(a, b + 1))
}

/** AI に1回聞いて、JSON を受け取る */
async function askJson(system, user, onProgress, signal) {
  const conn = connectionOf(loadSettings())
  if (!conn) throw new Error('AI の接続先が未設定です。設定で URL とモデルを登録してください。')
  const messages = [
    { role: 'system', content: system },
    { role: 'user', content: user },
  ]
  let full = ''
  for await (const chunk of streamChat(conn, messages, signal)) {
    if (chunk.delta) { full += chunk.delta; onProgress?.(full.length) }
  }
  return { raw: extractJson(full), model: conn.model }
}

const AI_MAX = 30000
/** 商談は終わりの話（次回の約束・条件）が大事なので、長いときは頭と終わりを残して途中を省く */
export function dealTranscript(segments) {
  const x = transcriptText(segments)
  if (x.length <= AI_MAX) return { text: x, cut: false }
  return { text: x.slice(0, 12000) + '\n（長いため、途中を省略）\n' + x.slice(-(AI_MAX - 12000)), cut: true }
}

/** URL で指定した AI で、商談を整理する */
export async function dealWithAI(segments, onProgress, signal) {
  const { text, cut } = dealTranscript(segments)
  const { raw, model } = await askJson(DEAL_PROMPT, text, onProgress, signal)
  const d = normalizeDeal(raw, model)
  if (!d) throw new Error('商談の整理が空でした。別のモデルで試してください。')
  return cut ? { ...d, cut: 1 } : d
}

/** URL で指定した AI で要約する */
export async function summarizeWithAI(segments, onProgress, signal) {
  const { raw, model } = await askJson(SUMMARY_PROMPT, transcriptText(segments).slice(0, AI_MAX), onProgress, signal)
  const s = normalizeSummary(raw, model)
  if (!s.agenda.length && !s.summary) throw new Error('要約が空でした。別のモデルで試してください。')
  return s
}
