// Word（.docx）を、外部ライブラリなしで組み立てる。
// 出力の中身は「ブロック」の並び（export の exportBlocks が作る）で、PDF（印刷）と同じものを使う。
//   { k: 'title' | 'meta' | 'h2' | 'h3' | 'p' | 'ul' | 'todo' | 'tr' | 'foot', … }
// zip は無圧縮（store）で作る。Word・Pages・Google ドキュメントで開ける。

const FONT = 'BIZ UDPゴシック'
const NAVY = '26335A'
const GRAY = '666666'

const xesc = (s) => String(s ?? '')
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** 文字の連なり。改行は <w:br/> にする */
function run(text, o = {}) {
  const pr = [
    o.b ? '<w:b/>' : '',
    o.color ? `<w:color w:val="${o.color}"/>` : '',
    o.sz ? `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>` : '',
  ].join('')
  const parts = String(text ?? '').split('\n')
  const body = parts.map((p, i) => `${i ? '<w:br/>' : ''}<w:t xml:space="preserve">${xesc(p)}</w:t>`).join('')
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}${body}</w:r>`
}
const tRun = (t) => (t ? run(` [${t}]`, { color: GRAY, sz: 17 }) : '')
const para = (runs, style, extra = '') => `<w:p>${style || extra ? `<w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ''}${extra}</w:pPr>` : ''}${runs}</w:p>`

function cell(content, w, o = {}) {
  return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}</w:tcPr>${content || para('')}</w:tc>`
}

function todoTable(rows) {
  const W = [500, 6300, 1900, 1600]
  const head = `<w:tr><w:trPr><w:tblHeader/></w:trPr>${['済', '内容', '担当', '期限'].map((h, i) => cell(para(run(h, { b: true }), 'Cell'), W[i], { fill: 'EEF1F7' })).join('')}</w:tr>`
  const body = rows.map((r) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    cell(para(run(r.done ? '✓' : '□'), 'Cell', '<w:jc w:val="center"/>'), W[0]),
    cell(para(run(r.text), 'Cell') + (r.logs.length ? para(run(r.logs.join('\n'), { color: GRAY, sz: 17 }), 'Cell') : ''), W[1]),
    cell(para(run(r.owner), 'Cell'), W[2]),
    cell(para(run(r.due), 'Cell'), W[3]),
  ].join('')}</w:tr>`).join('')
  const b = (s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/>`
  return `<w:tbl><w:tblPr><w:tblW w:w="10300" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(b).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${W.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${head}${body}</w:tbl>${para('')}`
}

function bodyXml(blocks) {
  return blocks.map((b) => {
    switch (b.k) {
      case 'title': return para(run(b.text), 'Title')
      case 'meta': return para(run(b.text, { color: GRAY, sz: 18 }), 'Meta')
      case 'h2': return para(run(b.text), 'Heading1')
      case 'h3': return para(run(b.text) + tRun(b.t), 'Heading2')
      case 'p':
        if (b.cls === 'out') return para(run('結論　', { b: true }) + run(b.text), 'Outcome')
        if (b.cls === 'muted') return para(run(b.text, { color: GRAY }))
        return para(run(b.text))
      case 'ul': return b.items.map((x) => para(run(x.text) + tRun(x.t), 'Bullet')).join('')
      case 'todo': return todoTable(b.rows)
      case 'tr': return b.items.map((x) => para((x.t ? run(`[${x.t}] `, { color: GRAY, sz: 17 }) : '') + run(x.text), 'Transcript')).join('')
      case 'foot': return para(run(b.text, { color: '888888', sz: 16 }), null, '<w:jc w:val="right"/><w:spacing w:before="360"/>')
      default: return ''
    }
  }).join('')
}

const DOC_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

function documentXml(blocks) {
  // A4・余白 上下16mm 左右14mm（PDF と同じ）
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${DOC_NS}><w:body>${bodyXml(blocks)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="907" w:right="794" w:bottom="907" w:left="794" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`
}

function stylesXml() {
  const st = (id, name, ppr, rpr, o = {}) => `<w:style w:type="paragraph" ${o.def ? 'w:default="1" ' : ''}w:styleId="${id}"><w:name w:val="${name}"/>${o.based ? `<w:basedOn w:val="${o.based}"/>` : ''}<w:next w:val="Normal"/>${o.q ? '<w:qFormat/>' : ''}<w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${DOC_NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${FONT}" w:hAnsi="${FONT}" w:eastAsia="${FONT}" w:cs="${FONT}"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
${st('Normal', 'Normal', '', '', { def: 1, q: 1 })}
${st('Title', 'Title', '<w:spacing w:after="60"/>', '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/>', { based: 'Normal', q: 1 })}
${st('Meta', 'Meta', `<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="6" w:color="${NAVY}"/></w:pBdr><w:spacing w:after="240"/>`, '', { based: 'Normal' })}
${st('Heading1', 'heading 1', `<w:keepNext/><w:spacing w:before="320" w:after="120"/><w:pBdr><w:left w:val="single" w:sz="24" w:space="6" w:color="${NAVY}"/></w:pBdr><w:outlineLvl w:val="0"/>`, `<w:b/><w:color w:val="${NAVY}"/><w:sz w:val="25"/><w:szCs w:val="25"/>`, { based: 'Normal', q: 1 })}
${st('Heading2', 'heading 2', '<w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/>', '<w:b/><w:sz w:val="22"/><w:szCs w:val="22"/>', { based: 'Normal', q: 1 })}
${st('Bullet', 'Bullet Item', '<w:ind w:left="360" w:hanging="240"/><w:spacing w:after="40"/>', '', { based: 'Normal' })}
${st('Outcome', 'Outcome', '<w:shd w:val="clear" w:color="auto" w:fill="F2F4F9"/><w:ind w:left="120" w:right="120"/><w:spacing w:before="60" w:after="120"/>', '', { based: 'Normal' })}
${st('Cell', 'Table Text', '<w:spacing w:after="0" w:line="260" w:lineRule="auto"/>', '<w:sz w:val="19"/><w:szCs w:val="19"/>', { based: 'Normal' })}
${st('Transcript', 'Transcript', '<w:spacing w:after="20"/>', '<w:sz w:val="19"/><w:szCs w:val="19"/>', { based: 'Normal' })}
</w:styles>`
}

/** 箇条書きの「・」は、段落の頭に文字で付ける（numbering.xml を持たないため） */
function withBullets(blocks) {
  return blocks.map((b) => (b.k === 'ul' ? { ...b, items: b.items.map((x) => ({ ...x, text: '・' + x.text })) } : b))
}

function files(blocks, title) {
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z')
  return {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    'docProps/core.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xesc(title)}</dc:title><dc:creator>MinutesStock</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`,
    'word/styles.xml': stylesXml(),
    'word/document.xml': documentXml(withBullets(blocks)),
  }
}

// ------------------------------------------------------------ zip（無圧縮）

let CRC_TABLE = null
function crc32(bytes) {
  if (!CRC_TABLE) {
    CRC_TABLE = new Uint32Array(256)
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; CRC_TABLE[n] = c >>> 0 }
  }
  let c = 0xFFFFFFFF
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8)
  return (c ^ 0xFFFFFFFF) >>> 0
}

export function zipStore(fileMap) {
  const enc = new TextEncoder()
  const d = new Date()
  const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1)
  const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate()
  const locals = [], centrals = []
  let offset = 0
  for (const [name, content] of Object.entries(fileMap)) {
    const nameB = enc.encode(name)
    const data = typeof content === 'string' ? enc.encode(content) : content
    const crc = crc32(data)
    const lh = new DataView(new ArrayBuffer(30))
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true)
    lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true)
    lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, nameB.length, true); lh.setUint16(28, 0, true)
    locals.push(new Uint8Array(lh.buffer), nameB, data)
    const ch = new DataView(new ArrayBuffer(46))
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true)
    ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true)
    ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, nameB.length, true)
    ch.setUint32(42, offset, true)
    centrals.push(new Uint8Array(ch.buffer), nameB)
    offset += 30 + nameB.length + data.length
  }
  const cdSize = centrals.reduce((a, b) => a + b.length, 0)
  const end = new DataView(new ArrayBuffer(22))
  const count = Object.keys(fileMap).length
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, count, true); end.setUint16(10, count, true)
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true)
  const parts = [...locals, ...centrals, new Uint8Array(end.buffer)]
  const out = new Uint8Array(parts.reduce((a, b) => a + b.length, 0))
  let p = 0
  for (const x of parts) { out.set(x, p); p += x.length }
  return out
}

/** ブロックの並びから .docx のバイト列を作る */
export function buildDocx(blocks, title = '') {
  return zipStore(files(blocks, title))
}
