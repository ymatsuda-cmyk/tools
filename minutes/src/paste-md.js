// paste-md.js — 画面からコピーした議事録(HTML)を、見出し・表・箇条書きを残した Markdown にして貼り付ける
//
// ふつうに貼り付けると見出しや表の形が消え、要約の形式を判別できなくなるため。
// 見出しか表を含むコピーのときだけ働き、それ以外は通常の貼り付けのまま。

const inline = (el) => el.textContent.replace(/\s+/g, ' ').trim()

export function htmlToMarkdown(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const out = []
  const walk = (el, depth) => {
    for (const n of el.childNodes) {
      if (n.nodeType === 3) { const t = n.textContent.replace(/\s+/g, ' ').trim(); if (t) out.push(t, ''); continue }
      if (n.nodeType !== 1) continue
      const tag = n.tagName
      if (/^(?:STYLE|SCRIPT|SVG|BUTTON|META|LINK|TITLE)$/i.test(tag)) continue
      if (/^H[1-6]$/.test(tag)) { const t = inline(n); if (t) out.push('', `${'#'.repeat(Number(tag[1]))} ${t}`, '') }
      else if (tag === 'TABLE') {
        const rows = [...n.rows].map((r) => `| ${[...r.cells].map((c) => inline(c).replace(/\|/g, '\\|')).join(' | ')} |`)
        if (rows.length) out.push('', rows[0], `|${' --- |'.repeat(n.rows[0].cells.length)}`, ...rows.slice(1), '')
      } else if (tag === 'UL' || tag === 'OL') list(n, depth)
      else if (tag === 'P' || !n.querySelector('h1,h2,h3,h4,h5,h6,p,ul,ol,table,div')) { const t = inline(n); if (t) out.push(t, '') }
      else walk(n, depth)
    }
  }
  const list = (el, depth) => {
    let no = 0
    for (const li of el.children) {
      if (/^[UO]L$/.test(li.tagName)) { list(li, depth + 1); continue }
      const copy = li.cloneNode(true)
      copy.querySelectorAll('ul,ol').forEach((x) => x.remove())
      const box = copy.querySelector('input[type="checkbox"]')
      const state = li.getAttribute('data-checked') ?? li.getAttribute('aria-checked')
      const checked = state != null ? state === 'true' : !!box?.hasAttribute('checked')
      const t = inline(copy)
      no += 1
      if (t) out.push(`${'  '.repeat(depth)}${box || state != null ? `- [${checked ? 'x' : ' '}]` : el.tagName === 'OL' ? `${no}.` : '-'} ${t}`)
      ;[...li.querySelectorAll('ul,ol')].filter((x) => x.parentElement.closest('li') === li).forEach((x) => list(x, depth + 1))
    }
    if (!depth) out.push('')
  }
  walk(doc.body, 0)
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim()
}

/** 入力欄に付ける。見出しか表のあるコピーを貼り付けたときだけ Markdown に直して入れる */
export function pasteAsMarkdown(ta) {
  ta.addEventListener('paste', (e) => {
    const html = e.clipboardData?.getData('text/html') || ''
    const plain = e.clipboardData?.getData('text/plain') || ''
    if (!/<(?:h[1-6]|table)[\s>]/i.test(html) || /^#{1,6}\s+\S/m.test(plain) || /^\s*(?:```|\{)/.test(plain)) return
    const md = htmlToMarkdown(html)
    if (!md) return
    e.preventDefault()
    ta.setRangeText(md, ta.selectionStart, ta.selectionEnd, 'end')
    ta.dispatchEvent(new Event('input', { bubbles: true }))
  })
}
