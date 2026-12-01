// src/mindmap.js — マインドマップ（markmap 用の Markdown を作る・本文パネル用の対応表を作る）
//
// 形式：  # 中心のテーマ  /  ## 大項目  /  - 子（2字下げで、さらに下の階層）
// 保存済みのもの（s.mindmap）があればそれを、無ければ要約の構成から組み立てる。
//
// 見やすさのため、枝には短いラベルだけを出し、元の文は「本文パネル」に出す。
//   大項目   … agenda[].label（10字以内）。無ければ topic を短くする
//   小項目   … points[].label（8字以内）。無ければ「見出し：本文」の見出し、それも無ければ text を短くする
//   事実     … points[].facts（15字以内×1〜3）。無ければ出さない
//   結論     … 「結論：」＋ agenda[].outcomeLabel。無ければ outcome を短くする
//   ToDo     … todos[].label ＋〔担当〕
// 短いラベル（label / outcomeLabel / facts）は要約のときに AI が出す。古い要約には無いので、上の順で代わりを作る。
import { splitPrefix } from '../../api/mindmap2/mindmap2.js'

const TAGS = /<\/?m[123]>/g
const clean = (t) => String(t ?? '').replace(TAGS, '').replace(/\s+/g, ' ').trim()
/** Markdown の1行に入れられる形（行頭の記号を外す）。ラベルの照合にも同じものを使う */
const one = (t) => clean(t).replace(/^[#\-*+]\s*/, '') || '（無題）'

/** 長い文を n 字までに縮める（末尾の句点は外す） */
export function shorten(text, n) {
  const t = clean(text).replace(/[。．.]$/, '')
  return t.length <= n ? t : t.slice(0, n - 1) + '…'
}

/** 「見出し：本文」「【見出し】本文」の見出しを取り出す。無ければ '' */
export function headOf(text) {
  const t = clean(text)
  const m = t.match(/^【([^】]{1,14})】/) || t.match(/^([^：:。、]{1,14})\s*[：:]\s*\S/)
  return m ? m[1].trim() : ''
}

/** Markdown → 木 { text, children }。見出し（#）と箇条書き（- * + 1.）の入れ子を読む */
export function parseOutline(md) {
  const root = { text: '', children: [], level: 0 }
  const stack = [root]
  let base = 0   // 直前の見出しの深さ（箇条書きは、その下に入る）
  for (const raw of String(md || '').replace(/\r\n?/g, '\n').split('\n')) {
    if (!raw.trim()) continue
    let level, text
    let m = raw.match(/^(#{1,6})\s+(.*)$/)
    if (m) { level = m[1].length; base = level; text = m[2] }
    else if ((m = raw.match(/^(\s*)(?:[-*+]|\d+\.)\s+(.*)$/))) { level = base + 1 + Math.floor(m[1].replace(/\t/g, '  ').length / 2); text = m[2] }
    else continue
    text = clean(text)
    if (!text) continue
    while (stack.length > 1 && stack[stack.length - 1].level >= level) stack.pop()
    const node = { text, children: [], level }
    stack[stack.length - 1].children.push(node)
    stack.push(node)
  }
  if (root.children.length === 1) return root.children[0]
  return { text: '', children: root.children, level: 0 }
}

/**
 * 要約の構成から、短いラベルのマインドマップを作る（AI は使わない）。
 * 各ノードの detail は本文パネルに出す元の文 { title, body, t, owner, due }
 */
export function outlineFromSummary(title, s) {
  const node = (text, detail, children = []) => ({ text: clean(text), detail, children: children.filter((c) => c.text) })
  const branches = []
  ;(s.agenda || []).forEach((a) => {
    const head = { title: clean(a.topic), body: a.outcome ? '結論：' + clean(a.outcome) : '', t: a.t }
    const kids = (a.points || []).map((p) => {
      const head = headOf(p.text)
      const label = clean(p.label) || head || shorten(p.text, 15)
      const body = head ? clean(p.text).replace(/^【[^】]*】\s*|^[^：:]*[：:]\s*/, '') : clean(p.text)   // 見出しはパネルの題に出すので本文からは外す
      const d = { title: label, body, t: p.t }
      const facts = (Array.isArray(p.facts) ? p.facts : []).map((f) => node(shorten(f, 18), d))
      return node(label, d, facts)
    })
    if (a.outcome) kids.push(node('結論：' + (clean(a.outcomeLabel) || shorten(a.outcome, 15)), { title: '結論', body: clean(a.outcome) }))
    branches.push(node(clean(a.label) || shorten(a.topic || '議題', 12), head, kids))
  })
  if ((s.decisions || []).length) {
    branches.push(node('決定事項', { title: '決定事項', body: `${s.decisions.length}件` },
      s.decisions.map((d) => node(clean(d.label) || shorten(d.text, 16), { title: '決定事項', body: clean(d.text), t: d.t }))))
  }
  if ((s.todos || []).length) {
    branches.push(node(`ToDo ${s.todos.length}件`, { title: 'ToDo', body: `${s.todos.length}件` },
      s.todos.map((t) => node((clean(t.label) || shorten(t.text, 14)) + (t.owner ? `〔${clean(t.owner)}〕` : ''),
        { title: 'ToDo', body: clean(t.text), owner: clean(t.owner), due: clean(t.due) }))))
  }
  if ((s.topics || []).length) {
    branches.push(node('未解決の論点', { title: '未解決の論点', body: `${s.topics.length}件` },
      s.topics.map((t) => node(shorten(t, 16), { title: '未解決の論点', body: clean(t) }))))
  }
  const root = { title: '会議のサマリ', body: clean(s.summary || s.cardSummary) }
  return { text: clean(title) || '議事録', detail: root, children: branches.filter((b) => b.text), level: 1 }
}

/** 木 → markmap 用の Markdown（# 中心 / ## 大項目 / - 子、2字下げで下の階層）。api/mindmap2 に渡す */
export function treeToMarkdown(tree) {
  const out = [`# ${one(tree.text)}`]
  for (const b of tree.children || []) {
    out.push(`## ${one(b.text)}`)
    const walk = (n, depth) => { out.push(`${'  '.repeat(depth)}- ${one(n.text)}`); (n.children || []).forEach((k) => walk(k, depth + 1)) }
    ;(b.children || []).forEach((k) => walk(k, 0))
  }
  return out.join('\n')
}

/** 要約の構成から作る Markdown（保存済みのマインドマップが無いとき・作り直すとき） */
export const mindmapMarkdown = (title, s) => treeToMarkdown(outlineFromSummary(title, s || {}))

/* ---------- 本文パネル用：ノード → 元の文 ----------
   ノードは「中心を除いた、大項目からのラベルの並び」で引く。
   手で直したマインドマップでも、ラベルと位置が要約と同じ枝なら本文が出る。 */
const SEP = '\u0001'

/** 要約から { ラベルの並び → detail } の表を作る。中心は '' */
export function mapDetails(title, s) {
  const tree = outlineFromSummary(title, s || {})
  const map = new Map([['', tree.detail]])
  const walk = (n, path) => {
    const key = path ? path + SEP + one(n.text) : one(n.text)
    if (n.detail && !map.has(key)) map.set(key, n.detail)
    ;(n.children || []).forEach((k) => walk(k, key))
  }
  ;(tree.children || []).forEach((b) => walk(b, ''))
  return map
}

/** Markdown の各ノード（空行を除いた行の順。markmap の前順と同じ）の「ラベルの並び」 */
export function nodePaths(md) {
  const stack = []
  const out = []
  for (const line of String(md || '').replace(/\r\n?/g, '\n').split('\n')) {
    if (!line.trim()) continue
    const h = line.match(/^(#{1,6})\s/)
    const li = line.match(/^(\s*)[-*+]\s/)
    const depth = h ? h[1].length - 1 : li ? 2 + Math.floor(li[1].length / 2) : 99
    stack.length = Math.min(stack.length, depth)
    stack[depth] = one(splitPrefix(line).label)
    out.push(depth === 0 ? '' : stack.slice(1, depth + 1).filter((x) => x != null).join(SEP))
  }
  return out
}
