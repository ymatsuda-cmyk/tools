// src/deal.js — 要約の種類「商談」：先方の悩み・求めていること・本音と、次回の進め方を整理する
//
// 通常の要約（会議）に重ねて、s.json の deal に持つ（会議の要約・ToDo・マーカーはそのまま残る）：
// deal: {
//   overview: "商談の概要",
//   situation / issues / wants: [{ text, t }],      // 先方の現状・悩みと課題・求めていること
//   insights: [{ quote, text, t }],                 // 先方の発言と、そこから読む本音（推測）
//   policy: "次回の方針", steps / asks: [{ text, t }],  // 進め方の順番・次回確認すること
//   good / improve: [{ text, t }],                  // 今回の振り返り
//   model, at, cut?: 1（文字起こしが長く、途中を省いて読ませた）, edited?
// }
// 項目を増やすときは DEAL_SECS と DEAL_SHAPE に足す（表示・編集・出力・マーカーは DEAL_SECS から作る）。
// 同じ形を読むところ：mac/minutes_worker.py の normalize_deal、claude-page/index.html の tidyDeal。

export const DEAL_SECS = [
  { k: 'd-overview', tab: '概要', title: '商談の概要', parts: [{ f: 'overview', type: 'text' }] },
  { k: 'd-needs', tab: '課題', title: '先方の現状と課題', parts: [{ f: 'situation', sub: '現状' }, { f: 'issues', sub: '悩み・課題' }, { f: 'wants', sub: '求めていること' }] },
  { k: 'd-insights', tab: '本音', title: '発言から読む先方の本音', note: '発言をもとにした AI の推測です。次回、確かめてください。', parts: [{ f: 'insights', type: 'insight' }] },
  { k: 'd-next', tab: '次回', title: '次回商談の進め方', parts: [{ f: 'policy', sub: '方針', type: 'text' }, { f: 'steps', sub: '進め方', type: 'steps' }, { f: 'asks', sub: '次回確認すること' }] },
  { k: 'd-review', tab: '振り返り', title: '今回の振り返り', parts: [{ f: 'good', sub: '良かった点' }, { f: 'improve', sub: '次に活かす点' }] },
]
const PARTS = DEAL_SECS.flatMap((x) => x.parts)
const isText = (p) => p.type === 'text'
const labelOf = (f) => { const x = DEAL_SECS.find((y) => y.parts.some((p) => p.f === f)); return x ? x.parts.find((p) => p.f === f).sub || x.tab : '' }

const DEAL_SHAPE = `"deal": {
    "overview": "商談の概要。相手・目的・話した内容・着地を3〜5文で",
    "situation": [{ "text": "先方の現状（体制・使っている仕組み・進め方など）", "t": "その発言の時刻 m:ss" }],
    "issues": [{ "text": "先方の悩み・課題", "t": "m:ss" }],
    "wants": [{ "text": "先方が求めていること・期待していること", "t": "m:ss" }],
    "insights": [{ "quote": "根拠にした先方の発言（文字起こしから短く抜き出す）", "text": "そこから読み取れる本音。「〜と考えている可能性がある」のように推測と分かる書き方で", "t": "m:ss" }],
    "policy": "次回商談の方針。何を決める場にするか、何を中心に話すかを1〜3文で",
    "steps": [{ "text": "次回の進め方・準備を、行う順に1件1文で", "t": "" }],
    "asks": [{ "text": "次回、先方に確認すること", "t": "" }],
    "good": [{ "text": "今回の商談で、自社側の良かった点", "t": "m:ss" }],
    "improve": [{ "text": "今回の反省点と、次にどうするか", "t": "m:ss" }]
  }`

const DEAL_RULES = `deal は、自社の営業担当が次の商談に備えるための、社内用の整理です。
- 文字起こしに話者名は付いていません。話の内容から自社側と先方を見分け、どちらの発言か判断できないものは、先方の発言として扱わないでください。
- situation・issues・wants は、先方が実際に話したことだけを書いてください。推測は insights だけに書きます。
- insights は、言いよどみ・繰り返し・質問の仕方・条件の付け方などから読み取れるものを2〜5件。必ず根拠の発言を quote に入れ、根拠が無いものは書かないでください。
- policy・steps・asks は、先方の課題と本音を踏まえた提案として、具体的に書いてください。
- good・improve は、発言に基づいて率直に書いてください。
- t は文字起こしにある時刻をそのまま使い、分からなければ "" にしてください。該当が無い項目は空配列で構いません。`

/** 商談だけを作る依頼（会議の要約が済んでいるとき・URL指定AI） */
export const DEAL_PROMPT = `あなたは、商談の文字起こしから先方の状況と次の一手を整理する、営業のアシスタントです。
文字起こしの各行の先頭にある [m:ss] は、その発言の時刻です。
必ず次のJSON形式だけで回答してください。前後に説明文やコードフェンスを付けないこと。

{
  ${DEAL_SHAPE}
}

${DEAL_RULES}
日本語で出力してください。`

/** 会議の要約の依頼に足す分（まとめて1回で作るとき） */
export const DEAL_ADDON = `この会議は商談です。上の JSON の最上位に、次の "deal" も加えてください（cardSummary・agenda などと同じ1つの JSON に入れる）。

  ${DEAL_SHAPE}

${DEAL_RULES}`

const str = (v) => (v == null || typeof v === 'object' ? '' : String(v)).trim()
const arr = (v) => (Array.isArray(v) ? v : v == null || v === '' ? [] : [v])

/** AI の出力 → 表示用の形。中身が無ければ null。{ deal: {…} } と、中身だけの両方を受ける */
export function normalizeDeal(raw, model) {
  const r = raw && typeof raw === 'object' ? (raw.deal && typeof raw.deal === 'object' ? raw.deal : raw) : {}
  const d = {}
  let any = false
  for (const p of PARTS) {
    if (isText(p)) d[p.f] = str(r[p.f])
    else {
      d[p.f] = arr(r[p.f]).map((x) => {
        const o = typeof x === 'object' ? x || {} : { text: x }
        return { ...(p.type === 'insight' ? { quote: str(o.quote).replace(/^「([\s\S]*)」$/, '$1') } : {}), text: str(o.text), t: str(o.t) }
      }).filter((x) => x.text || x.quote)
    }
    if (d[p.f].length) any = true
  }
  if (!any) return null
  d.model = str(r.model || model) || '—'
  d.at = Number(r.at) || Date.now()
  if (r.cut) d.cut = 1
  if (r.edited) d.edited = Number(r.edited) || Date.now()
  return d
}

/** マーカー用：場所（loc）→ 文章 */
export function dealTexts(d) {
  const o = {}
  if (!d) return o
  for (const p of PARTS) {
    if (isText(p)) { if (d[p.f]) o[`deal:${p.f}`] = d[p.f]; continue }
    ;(d[p.f] || []).forEach((x, i) => { if (x.quote) o[`deal:${p.f}:${i}:quote`] = x.quote; if (x.text) o[`deal:${p.f}:${i}`] = x.text })
  }
  return o
}
export const dealLocLabel = (loc) => `商談（${labelOf(String(loc).split(':')[1])}）`
export const dealOrder = (loc) => PARTS.findIndex((p) => p.f === String(loc).split(':')[1])

/** 本文。m(loc, text)＝マーカー付きの HTML、tchip(t)＝時刻のボタン */
export function dealHTML(d, m, tchip) {
  const li = (p, x, i) => `<li><span>${m(`deal:${p.f}:${i}`, x.text)} ${tchip(x.t)}</span></li>`
  const part = (p) => {
    const v = d[p.f]
    const head = p.sub ? `<h3 class="sub">${p.sub}</h3>` : ''
    const none = `${head}<p class="muted">この商談からは読み取れませんでした。</p>`
    if (!v || !v.length) return none
    if (isText(p)) return `${head}<p${p.f === 'policy' ? ' class="outcome"' : ''}>${m(`deal:${p.f}`, v)}</p>`
    if (p.type === 'insight') {
      return `<ul class="insights">${v.map((x, i) => `<li>${x.quote ? `<blockquote>「${m(`deal:${p.f}:${i}:quote`, x.quote)}」 ${tchip(x.t)}</blockquote>` : ''}
        <p><span class="ol">本音</span>${m(`deal:${p.f}:${i}`, x.text)}${x.quote ? '' : ' ' + tchip(x.t)}</p></li>`).join('')}</ul>`
    }
    if (p.type === 'steps') return `${head}<ol class="dsteps">${v.map((x, i) => li(p, x, i)).join('')}</ol>`
    return `${head}<ul class="dots">${v.map((x, i) => li(p, x, i)).join('')}</ul>`
  }
  return DEAL_SECS.map((x) => `<section class="ssec" data-sec="${x.k}"><h2>${x.title}</h2>${x.note ? `<p class="muted sm">${x.note}</p>` : ''}${x.parts.map(part).join('')}</section>`).join('')
}

/** 出力（PDF・Word・Markdown）のブロック */
export function dealBlocks(d) {
  const B = []
  for (const x of DEAL_SECS) {
    B.push({ k: 'h2', text: x.title })
    if (x.note) B.push({ k: 'p', cls: 'muted', text: x.note })
    for (const p of x.parts) {
      const v = d[p.f]
      if (!v || !v.length) continue
      if (p.sub) B.push({ k: 'h3', text: p.sub })
      if (isText(p)) B.push({ k: 'p', text: v })
      else B.push({ k: 'ul', items: v.map((y, i) => ({ text: (p.type === 'steps' ? `${i + 1}. ` : '') + (y.quote ? `「${y.quote}」→ ${y.text}` : y.text), t: y.t })) })
    }
  }
  return B
}

/* ---------- 手直し ---------- */
const attr = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')

export const blankDealRow = (f) => (f === 'insights' ? { quote: '', text: '', t: '' } : { text: '', t: '' })

export function dealEditorHTML(d) {
  const del = (f, i) => `<button type="button" class="ib edel" data-act="e-del" data-list="${f}" data-i="${i}" aria-label="この行を消す">×</button>`
  const row = (p, x, i) => `<div class="erow${p.type === 'insight' ? ' insight' : ''}" data-list="${p.f}" data-i="${i}">
      ${p.type === 'insight' ? `<textarea class="ein" data-f="quote" rows="2" placeholder="先方の発言" aria-label="先方の発言">${attr(x.quote)}</textarea>` : ''}
      <textarea class="ein" data-f="text" rows="2" ${p.type === 'insight' ? 'placeholder="読み取れる本音" aria-label="本音"' : 'aria-label="本文"'}>${attr(x.text)}</textarea>
      <input class="etm" data-f="t" value="${attr(x.t)}" placeholder="時刻" inputmode="numeric" aria-label="時刻（例 12:30）">${del(p.f, i)}</div>`
  const part = (p) => `${p.sub ? `<h3 class="esub">${p.sub}</h3>` : ''}${isText(p)
    ? `<textarea class="ein" data-k="${p.f}" rows="4" aria-label="${p.sub || '概要'}">${attr(d[p.f])}</textarea>`
    : `${(d[p.f] || []).map((x, i) => row(p, x, i)).join('')}<button type="button" class="btn sm" data-act="e-add" data-list="${p.f}">＋ 追加</button>`}`
  return `<form class="editor" id="editor" data-edit="deal">
    ${DEAL_SECS.map((x) => `<section class="esec" data-sec="${x.k}"><h2>${x.title}</h2>${x.parts.map(part).join('')}</section>`).join('')}
    <p class="muted sm">時刻は 1:23 や 1:02:03 の形で入れます（空でも構いません）。</p>
    <div class="acts"><button type="button" class="btn main" data-act="e-save">保存</button><button type="button" class="btn" data-act="e-cancel">キャンセル</button><span class="msg" id="edMsg" role="alert"></span></div>
  </form>`
}

export function readDealDraft(root) {
  const d = {}
  for (const p of PARTS) {
    if (isText(p)) { d[p.f] = root.querySelector(`[data-k="${p.f}"]`)?.value ?? ''; continue }
    d[p.f] = [...root.querySelectorAll(`.erow[data-list="${p.f}"]`)].map((r) => {
      const v = (f) => r.querySelector(`[data-f="${f}"]`)?.value ?? ''
      return { ...(p.type === 'insight' ? { quote: v('quote') } : {}), text: v('text'), t: v('t') }
    })
  }
  return d
}

/** 下書き → 商談。時刻の書き間違いがあれば { err } */
export function dealFromDraft(draft, prev, parseT) {
  for (const p of PARTS) {
    if (isText(p)) continue
    const bad = draft[p.f].map((x) => x.t.trim()).find((t) => t && parseT(t) == null)
    if (bad) return { err: `時刻「${bad}」は読み取れません。1:23 や 1:02:03 の形で入れてください。` }
  }
  const d = normalizeDeal({ ...draft, model: prev?.model, at: prev?.at, cut: prev?.cut, edited: Date.now() })
  return d ? { d } : { err: 'どれか1つは入れてください。' }
}
