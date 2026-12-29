// src/ingest.js — 「今すぐ取り込む」のダイアログ：同期待ち・文字起こし待ちを確かめて、今すぐ処理する（管理者だけ）
//
//   依頼    ：GAS の run → minutes-data の run/req.json → Mac の mac/run_watch.py が拾う
//   進み具合：Mac が run/state.json に書く（会議名などは管理者の鍵で暗号化）→ ここで読む
//   閉じても依頼は続く。開き直すと続きが見え、閉じている間に終わったら短い知らせを出す
import { openJson, unwrapDek } from './crypto.js'

const ACK_MS = 60000            // Mac が依頼を拾うまでに待つ長さ（見張りは約10秒おき）
const STALE_MS = 15 * 60000     // 処理中なのに、これだけ知らせが無ければ「応答なし」
const LABEL = { sync: '同期待ち', tw: '文字起こし待ち', redo: '文字起こし待ち', get: '取得中', asr: '文字起こし中', reg: '登録中', done: '完了', err: '失敗' }
const RUNNING = ['get', 'asr', 'reg']
const pad = (n) => String(n).padStart(2, '0')
const stamp = (ms) => { const d = new Date(ms); return `${d.getMonth() + 1}/${d.getDate()} ${pad(d.getHours())}:${pad(d.getMinutes())}` }

/** app: { S, gasS, modal, toast, refresh, esc, ago } */
export function createIngest({ S, gasS, modal, toast, refresh, esc, ago }) {
  const blank = () => ({ repo: null, st: null, body: null, ask: null, err: '', netErr: '', loaded: false })
  let R = blank()
  let timer = 0
  const box = () => document.querySelector('#ingest')
  const items = () => R.body?.items || []
  const count = (...s) => items().filter((x) => s.includes(x.st)).length
  const macBusy = () => !!R.st && R.st.phase !== 'idle'
  const macDead = () => R.err === 'NOACK' || (macBusy() && Date.now() - R.st.at > STALE_MS)
  const locked = () => !!R.ask || (macBusy() && !macDead())
  /** 鍵をかけた・開き直したあとは、前の内容を持ち越さない */
  const same = () => { if (R.repo !== S.R) { R = blank(); R.repo = S.R } }

  function open() {
    if (!S.admin) return
    same()
    modal('取り込み', '<div id="ingest" class="ing"></div><div id="ingSay" class="sr" aria-live="polite" aria-atomic="true"></div>', { wide: true })
    paint()
    poll()
  }

  async function ask(cmd) {
    if (locked()) return
    const me = R
    const mine = me.ask = { cmd, id: null, at: Date.now() }
    me.err = ''
    paint()
    try {
      const q = await gasS('run', { cmd })
      mine.id = q.id; mine.at = Date.now()
    } catch (e) {
      me.ask = null
      me.err = e.message === 'unknown action' ? 'GAS が古い版です。Code.gs を入れ替えて、デプロイし直してください。' : e.message
    }
    paint()
    poll()
  }

  async function poll() {
    clearTimeout(timer)
    if (!S.R) return
    same()
    const me = R
    const was = locked()
    try {
      const st = await S.R.json('run/state.json')
      const body = st ? await openJson(await unwrapDek(st.k[S.gid], S.privs[S.gid]), st.d) : null
      if (me !== R || S.R !== me.repo) return
      R.st = st; R.body = body; R.netErr = ''
      if (R.err === 'NOACK' && st && Date.now() - st.at < ACK_MS) R.err = ''
      if (R.ask?.id && st?.req === R.ask.id) R.ask = null
      else if (R.ask?.id && Date.now() - R.ask.at > ACK_MS) { R.ask = null; R.err = 'NOACK' }
    } catch (e) {
      if (me !== R || S.R !== me.repo) return
      R.netErr = e.message
      if (R.ask?.id && Date.now() - R.ask.at > ACK_MS) R.ask = null
    }
    R.loaded = true
    paint()
    if (was && !locked()) finished()
    clearTimeout(timer)
    // 依頼の結果を待つ間は、閉じていても見に行く。何も無ければ、開いている間だけ
    if (locked()) timer = setTimeout(poll, 4000)
    else if (box()) timer = setTimeout(() => { if (box() && !document.hidden) poll() }, 20000)
  }

  function finished() {
    const bad = message()
    const wait = count('sync', 'tw', 'redo'), done = count('done'), err = count('err')
    const text = bad || (done || err ? `取り込みが終わりました（完了 ${done}件${err ? `・失敗 ${err}件` : ''}）` : `待ちは ${wait}件です`)
    const say = document.querySelector('#ingSay')
    if (say) say.textContent = text
    else toast(text, !!bad || !!err, 6000)
    if (done) refresh()
  }

  /* ---------- 表示 ---------- */
  const message = () => R.netErr || (macDead() ? 'Mac から応答がありません。Mac が起動しているか、見張り役（run_watch）が動いているかを確かめてください。' : R.err || R.body?.error || '')

  function chips() {
    const chip = (lv, name, st) => `<span class="stchip ${lv}"><span class="sti" aria-hidden="true">${lv === 'ok' ? '✓' : '!'}</span><span class="stn">${esc(name)}</span><span class="sts">${esc(st)}</span></span>`
    if (!R.st) return macDead() ? chip('bad', 'Mac', '応答なし') : ''
    return chip(macDead() ? 'bad' : 'ok', 'Mac', macDead() ? '応答なし' : { running: '処理中', checking: '確認中', finishing: '仕上げ中' }[R.st.phase] || '正常')
      + (R.body?.accounts || []).map((a) => {
        const err = a.cliErr || (a.ok ? '' : a.err || '取得失敗')
        return chip(!err ? 'ok' : a.ok ? 'warn' : 'bad', 'PLAUD ' + String(a.name).replace(/^account/, ''), !err ? '正常' : /ログイン|トークン|期限/.test(err) ? '要ログイン' : '取得失敗')
      }).join('')
  }

  function row(x) {
    const min = x.dur ? Math.max(1, Math.round(x.dur / 60)) : 0
    const sub = [x.start && stamp(x.start), min && `${min}分`,
      x.src === 'audio' ? '音声' : x.src === 'redo' ? '再取得' : 'PLAUD' + (x.acc ? ' ' + x.acc.replace(/^account/, '') : '')].filter(Boolean).join('・')
    const run = RUNNING.includes(x.st)
    const t = x.st === 'asr' && x.since ? Math.floor((Date.now() - x.since) / 60000) : 0
    return `<li><div class="rt"><div>${esc(x.title || '（無題）')}</div><small>${esc(sub)}</small>${x.st === 'err' && x.err ? `<small class="bad">${esc(x.err)}</small>` : ''}</div>
      <span class="rst r-${run ? 'run' : x.st}">${LABEL[x.st] || esc(x.st)}${t > 0 ? ` ${t}分` : ''}</span></li>`
  }

  /** 一覧がいつの情報か。処理中は進み具合が届いた時刻、それ以外は最後に確かめられた時刻 */
  function asOf() {
    const at = macBusy() && R.st.phase !== 'checking' ? R.st.at : R.st?.checked
    return at ? `<p class="ing-at"><b>${stamp(at)}</b> 時点の情報<span>${ago(at)}</span></p>` : ''
  }

  function goLabel(wait) {
    if (R.ask?.cmd === 'run') return '依頼中…'
    if (macBusy() && !macDead() && R.st.phase !== 'checking') {
      if (R.st.phase === 'finishing') return 'MinutesStock に反映中…'
      const all = items().length
      return all ? `処理中（${Math.min(all, count('done', 'err') + 1)} / ${all}）` : '処理中…'
    }
    return wait ? `今すぐ実行（${wait}件）` : R.st?.checked ? '待ちはありません' : '今すぐ実行'
  }

  function paint() {
    const el = box()
    if (!el || !S.R) return
    const focus = document.activeElement?.dataset?.ing
    const checking = R.ask?.cmd === 'check' || (!R.ask && R.st?.phase === 'checking' && !macDead())
    const lock = locked()
    const err = lock ? '' : message()
    const sync = count('sync'), asr = count('tw', 'redo'), run = count(...RUNNING), wait = sync + asr + count('err')
    let main
    if (!R.loaded) main = '<p class="rnone">読み込んでいます…</p>'
    else if (checking) main = `<div class="ing-wait"><i class="ing-spin" aria-hidden="true"></i><b>${R.ask ? '依頼中' : 'Mac が確認中'}</b><span>結果が届くと、一覧を表示します</span></div>`
    else if (!R.st?.checked && !items().length && !lock) main = err ? '' : '<p class="rnone">まだ確認していません。「待ちを確認」を押してください。</p>'
    else main = `<div class="rnums"><div class="rnum ${sync ? 'on' : ''}"><span>同期待ち</span><b>${sync}</b></div>
        <div class="rnum ${asr + run ? 'on' : ''}"><span>${run ? '処理中' : '文字起こし待ち'}</span><b>${run || asr}</b></div>
        <div class="rnum"><span>完了</span><b>${count('done')}</b></div></div>
      ${items().length ? `<ul class="rlist">${items().map(row).join('')}</ul>` : lock || err ? '' : '<p class="rnone">すべて取り込み済みです</p>'}`
    el.innerHTML = `<div class="stchips">${chips()}</div>
      ${checking ? '' : asOf()}
      ${err ? `<p class="rerr">${esc(err)}</p>` : ''}
      ${main}
      <div class="ing-foot"><button class="btn" data-ing="check" ${lock || !R.loaded ? 'disabled' : ''}>${checking ? '依頼中…' : '待ちを確認'}</button>
        <button class="btn main" data-ing="run" ${lock || !wait ? 'disabled' : ''}>${checking ? '今すぐ実行' : goLabel(wait)}</button></div>`
    if (focus) el.querySelector(`[data-ing="${focus}"]`)?.focus()
  }

  document.addEventListener('click', (e) => { const b = e.target.closest?.('[data-ing]'); if (b && !b.disabled) ask(b.dataset.ing) })
  setInterval(() => { if (box()) paint() }, 15000)   // 「○分前」と経過時間を進める
  document.addEventListener('visibilitychange', () => { if (!document.hidden && box()) poll() })
  return { open }
}
