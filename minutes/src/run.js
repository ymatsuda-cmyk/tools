// src/run.js — 取り込み（run.html）：同期待ち・文字起こし待ちを見て、今すぐ処理する。管理者だけ
//
//   依頼  ：GAS の run → minutes-data の run/req.json → Mac の mac/run_watch.py が拾う
//   進み具合：Mac が run/state.json に書く（会議名などは管理者の鍵で暗号化）→ ここで読む
//   ログイン：MinutesStock と同じ保管庫（この端末のパスコード・Face ID）で開く。初めての設定は MinutesStock で行う
import { openBundle, importPriv, openJson, unwrapDek } from './crypto.js'
import { gas, repo } from './store.js'
import { bioOk, bioRegistered, bioUnlock, bioForget } from './bio.js'
import { vaultExists, vaultOpen, vaultData, vaultLock, MAX_FAIL } from './vault.js'

const $ = (s) => document.querySelector(s)
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
const pad = (n) => String(n).padStart(2, '0')
const ago = (ms) => { const m = Math.round((Date.now() - ms) / 60000); return m < 1 ? 'たった今' : m < 60 ? `${m}分前` : m < 1440 ? `${Math.round(m / 60)}時間前` : `${Math.round(m / 1440)}日前` }

const ACK_MS = 60000            // Mac が依頼を拾うまでに待つ長さ（見張りは約10秒おき）
const STALE_MS = 15 * 60000     // 処理中なのに、これだけ知らせが無ければ「応答なし」
const FRESH_MS = 3 * 60000      // 開いたとき、これより古い一覧なら調べ直す
const LABEL = { sync: '同期待ち', tw: '文字起こし待ち', redo: '文字起こし待ち', get: '取得中', asr: '文字起こし中', reg: '登録中', done: '完了', err: '失敗' }
const RUNNING = ['get', 'asr', 'reg']

const R = { gh: null, gid: null, priv: null, session: null, exp: 0, st: null, body: null, ask: null, err: '', netErr: '', timer: 0, tick: 0, act: Date.now(), gen: 0 }

/* ---------- ログイン ---------- */
function gate(inner, msg = '') {
  $('#app').hidden = true
  $('#gate').hidden = false
  $('#gate').innerHTML = `<div class="gate-card"><h1 class="gate-title">取り込み</h1>${inner}<p class="gate-msg" id="gateMsg" role="alert">${esc(msg)}</p></div>`
}

function showGate(msg = '') {
  if (!vaultExists()) {
    gate('<p class="gate-sub">この端末は、まだ設定されていません。先に MinutesStock を開いて設定してください。</p><a class="btn main wide" href="./">MinutesStock を開く</a>', msg)
    return
  }
  gate(`<form id="f" class="gate-form"><label for="pw">パスコード（MinutesStock と同じ）</label>
      <input id="pw" type="password" autocomplete="current-password" required>
      <button class="btn main wide" type="submit">開く</button></form>
    ${bioOk() && bioRegistered() ? '<button class="btn wide" id="bio">Face ID・Touch ID で開く</button>' : ''}
    <p class="gate-hint">誤入力が${MAX_FAIL}回続くと、この端末の設定を消します。</p>`, msg)
  $('#pw').focus()
  $('#f').addEventListener('submit', (e) => { e.preventDefault(); if ($('#pw').value) open($('#pw').value) })
  $('#bio')?.addEventListener('click', async () => {
    try { await open(await bioUnlock(), true) } catch { showGate('Face ID・Touch ID で開けませんでした。パスコードを入れてください。') }
  })
}

async function open(pass, bio = false) {
  document.querySelectorAll('#gate button').forEach((b) => { b.disabled = true })
  $('#gateMsg').textContent = '開いています…'
  try {
    await vaultOpen(pass)
  } catch (e) {
    if (e.message === 'WIPED') { bioForget(); showGate(`誤入力が${MAX_FAIL}回続いたため、この端末の設定を消しました。`) }
    else if (e.message === 'BADPASS') { if (bio) bioForget(); showGate(bio ? 'パスコードが変わっています。パスコードを入れてください。' : `パスコードが違います（あと${e.left}回）。`) }
    else showGate(e.message)
    return
  }
  try {
    const code = vaultData().code
    const d = await gas('login', { code })
    if (!d.admin) throw new Error('この画面を使えるのは管理者だけです。')
    const b = await openBundle(code, d.bundle)
    R.gh = repo(b.gh); R.gid = d.gid; R.session = d.session; R.exp = d.exp
    R.priv = await importPriv(b.keys[d.gid])
  } catch (e) { lock(e.message || '開けませんでした。'); return }
  $('#gate').hidden = true
  $('#app').hidden = false
  R.act = Date.now()
  R.tick = setInterval(paint, 15000)   // 経過時間と「○分前」を進める
  paint()
  await poll()
  if (R.gh && !busy() && Date.now() - (R.st?.checked || 0) > FRESH_MS) ask('check')
}

function lock(msg = '') {
  clearTimeout(R.timer); clearInterval(R.tick)
  Object.assign(R, { gh: null, priv: null, session: null, st: null, body: null, ask: null, err: '', netErr: '', gen: R.gen + 1 })
  vaultLock()
  $('#main').innerHTML = ''
  showGate(typeof msg === 'string' ? msg : '')
}

/* ---------- 依頼と進み具合 ---------- */
const macBusy = () => !!R.st && R.st.phase !== 'idle'
const busy = () => !!R.ask || macBusy()
const macDead = () => R.err === 'NOACK' || (macBusy() && Date.now() - R.st.at > STALE_MS)

async function ask(cmd) {
  if (R.ask) return
  const mine = R.ask = { cmd, id: null, at: Date.now() }
  R.err = ''
  paint()
  try {
    if (Date.now() > R.exp - 120000) {
      const d = await gas('login', { code: vaultData().code })
      R.session = d.session; R.exp = d.exp
    }
    const q = await gas('run', { session: R.session, cmd })
    if (R.ask !== mine) return
    mine.id = q.id; mine.at = Date.now()
  } catch (e) {
    if (R.ask !== mine) return
    R.ask = null
    R.err = e.message === 'unknown action' ? 'GAS が古い版です。Code.gs を入れ替えて、デプロイし直してください。' : e.message
  }
  paint()
  poll()
}

async function poll() {
  clearTimeout(R.timer)
  if (!R.gh) return
  const gen = R.gen
  try {
    const st = await R.gh.json('run/state.json')
    const body = st ? await openJson(await unwrapDek(st.k[R.gid], R.priv), st.d) : null
    if (gen !== R.gen) return
    const was = macBusy()
    R.st = st; R.body = body; R.netErr = ''
    if (R.err === 'NOACK' && st && Date.now() - st.at < ACK_MS) R.err = ''
    if (R.ask?.id && st?.req === R.ask.id) R.ask = null
    else if (R.ask?.id && Date.now() - R.ask.at > ACK_MS) { R.ask = null; R.err = 'NOACK' }
    if (was && !macBusy()) $('#say').textContent = `終わりました。完了 ${count('done')}件、失敗 ${count('err')}件`
  } catch (e) {
    if (gen !== R.gen) return
    R.netErr = e.message
    if (R.ask?.id && Date.now() - R.ask.at > ACK_MS) R.ask = null
  }
  paint()
  clearTimeout(R.timer)
  R.timer = setTimeout(() => { if (!document.hidden) poll() }, busy() ? 4000 : 20000)
}

/* ---------- 表示 ---------- */
const items = () => R.body?.items || []
const count = (...s) => items().filter((x) => s.includes(x.st)).length

function chips() {
  const chip = (lv, name, st) => `<span class="stchip ${lv}"><span class="sti" aria-hidden="true">${lv === 'ok' ? '✓' : '!'}</span><span class="stn">${esc(name)}</span><span class="sts">${esc(st)}</span></span>`
  const mac = macDead() ? chip('bad', 'Mac', '応答なし') : R.st ? chip('ok', 'Mac', { running: '処理中', checking: '確認中', finishing: '仕上げ中' }[R.st.phase] || '正常') : chip('warn', 'Mac', '確認中')
  return mac + (R.body?.accounts || []).map((a) => {
    const err = a.cliErr || (a.ok ? '' : a.err || '取得失敗')
    return chip(!err ? 'ok' : a.ok ? 'warn' : 'bad', 'PLAUD ' + String(a.name).replace(/^account/, ''), !err ? '正常' : /ログイン|トークン|期限/.test(err) ? '要ログイン' : '取得失敗')
  }).join('')
}

function row(x) {
  const d = x.start ? new Date(x.start) : null
  const min = x.dur ? Math.max(1, Math.round(x.dur / 60)) : 0
  const sub = [d && `${d.getMonth() + 1}/${d.getDate()} ${pad(d.getHours())}:${pad(d.getMinutes())}`, min && `${min}分`,
    x.src === 'audio' ? '音声' : x.src === 'redo' ? '再取得' : 'PLAUD' + (x.acc ? ' ' + x.acc.replace(/^account/, '') : '')].filter(Boolean).join('・')
  const run = RUNNING.includes(x.st)
  const t = x.st === 'asr' && x.since ? Math.floor((Date.now() - x.since) / 60000) : 0
  return `<li><div class="rt"><div>${esc(x.title || '（無題）')}</div><small>${esc(sub)}</small>${x.st === 'err' && x.err ? `<small class="bad">${esc(x.err)}</small>` : ''}</div>
    <span class="rst r-${run ? 'run' : x.st}">${LABEL[x.st] || esc(x.st)}${t > 0 ? ` ${t}分` : ''}</span></li>`
}

function goLabel(wait) {
  if (R.ask?.cmd === 'run') return 'Mac に依頼しています…'
  if (R.ask || R.st?.phase === 'checking') return '待ちを確認しています…'
  if (macBusy() && !macDead()) {
    if (R.st.phase === 'finishing') return 'MinutesStock に反映しています…'
    const all = items().length, now = Math.min(all, count('done', 'err') + 1)
    return all ? `処理しています（${now} / ${all}）` : '処理しています…'
  }
  return wait ? `今すぐ実行（${wait}件）` : '待ちはありません'
}

function paint() {
  if (!R.gh) return
  const sync = count('sync'), asr = count('tw', 'redo'), run = count(...RUNNING), wait = sync + asr + count('err')
  const locked = !!R.ask || (macBusy() && !macDead())
  const err = R.netErr || (macDead() ? 'Mac から応答がありません。Mac が起動しているか、見張り役（run_watch）が動いているかを確かめてください。' : R.err || R.body?.error || '')
  const focus = document.activeElement?.id
  $('#main').innerHTML = `<div class="rbox">
    <div class="stchips">${chips()}</div>
    <div class="rnums"><div class="rnum ${sync ? 'on' : ''}"><span>同期待ち</span><b>${sync}</b></div>
      <div class="rnum ${asr + run ? 'on' : ''}"><span>${run ? '処理中' : '文字起こし待ち'}</span><b>${run || asr}</b></div>
      <div class="rnum"><span>完了</span><b>${count('done')}</b></div></div>
    <button class="btn main wide rgo" id="go" ${locked || !wait ? 'disabled' : ''}>${goLabel(wait)}</button>
    ${err ? `<p class="rerr">${esc(err)}</p>` : ''}
    ${items().length ? `<ul class="rlist">${items().map(row).join('')}</ul>` : R.st?.checked && !err && !locked ? '<p class="rnone">すべて取り込み済みです</p>' : ''}
    <div class="rfoot"><span class="muted sm">${R.st?.checked ? `最終確認 ${ago(R.st.checked)}` : ''}</span><button class="btn sm" id="re" ${locked ? 'disabled' : ''}>PLAUD を再確認</button></div>
  </div>`
  if (focus === 'go' || focus === 're') $('#' + focus)?.focus()
}

$('#main').addEventListener('click', (e) => {
  const id = e.target.closest('button')?.id
  if (id === 'go') ask('run')
  if (id === 're') ask('check')
})
$('#lock').addEventListener('click', () => lock())

/* 放置したら鍵をかける（MinutesStock の設定と同じ時間）。Mac の処理は、閉じても続く */
for (const ev of ['pointerdown', 'keydown', 'wheel', 'touchstart']) addEventListener(ev, () => { R.act = Date.now() }, { capture: true, passive: true })
function idle() {
  const v = localStorage.getItem('m2.idle')
  const m = v == null ? 15 : Math.max(0, Number(v) || 0)
  if (R.gh && m && Date.now() - R.act > m * 60000) lock('しばらく操作がなかったので、鍵をかけました。')
}
setInterval(idle, 10000)
document.addEventListener('visibilitychange', () => { if (!document.hidden) { idle(); poll() } })

showGate()
