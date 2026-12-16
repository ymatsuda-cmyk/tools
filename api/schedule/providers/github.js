/**
 * GitHub（ダッシュボードの保存先リポジトリ）から読み込む取得元（読み込み専用）。
 *
 * ダッシュボードの「設定 > データ > GitHub」で接続したリポジトリの、保存フォルダ
 * （既定は dashboard）の下にある「名前」のフォルダから schedule.enc.json を読む。
 *
 *   data リポジトリ / dashboard / <名前> / schedule.enc.json
 *
 * <名前> は account.name（無ければ account.id）。ファイルはダッシュボード本体と同じ
 * パスフレーズで暗号化してある（common/ghvault.js の ghvault/v1 形式）。書き込みは
 * Mac の mac/scripts/github/github_aes_sync.py（"envelope": "ghvault"）が行う。
 *
 * 読み込みそのものはダッシュボードが用意する globalThis.DashboardData に任せる
 * （トークンとパスフレーズをこのモジュールに渡さないため）。
 * 以前の "provider": "jsonbin" もこの取得元で読む（binId/apiKey は使わない）。
 */

export const id = 'github'
export const label = 'GitHub（ダッシュボードの保存先・暗号化）'
export const FILE = 'schedule.enc.json'

export const FIELDS = [
  {
    key: 'name',
    label: '名前（フォルダ名）',
    placeholder: '例: jba',
    hint: '空欄ならアカウントの id。半角英数字と . _ - が使えます'
  }
]

const NAME_RE = /^[A-Za-z0-9._-]{1,64}$/

export function folderName(account) {
  const name = String((account && (account.name || account.id)) || '').trim()
  if (!NAME_RE.test(name) || name.includes('..')) {
    throw new Error(`名前「${name}」はフォルダ名に使えません（半角英数字と . _ - だけにしてください）`)
  }
  return name
}

function store() {
  const s = globalThis.DashboardData
  return s && s.ready() ? s : null
}

export function redirectUri() {
  return ''
}

/* サインインの概念は無い。ダッシュボードがGitHubに接続済みかと、名前が正しいかだけ見る */
export async function status(account) {
  if (!store()) return { signedIn: false, error: 'GitHub（設定 > データ）に接続すると読めます' }
  try {
    folderName(account)
  } catch (err) {
    return { signedIn: false, error: err.message }
  }
  return { signedIn: true }
}

export async function signIn(account) {
  return status(account)
}

export async function signOut() {
  return { signedIn: true }
}

async function readList(account) {
  const s = store()
  if (!s) throw new Error('GitHub（設定 > データ）に接続すると読めます')
  const name = folderName(account)
  const json = await s.read(name, FILE)
  if (json == null) return [] // まだ何も置かれていない
  return unwrap(json)
}

export async function events(account, { from, to }) {
  const raw = await readList(account)
  return raw
    .map(toEvent)
    .filter((e) => e.start)
    .filter((e) => {
      // allDayは終了時刻を持たないことがあるので、翌日0時を仮の終わりとして扱う
      const effEnd = e.end || (e.allDay ? new Date(e.start.getTime() + 24 * 3600 * 1000) : e.start)
      return e.start < to && effEnd > from
    })
}

/**
 * 2通りの書き方を受け付ける（NDJSONは想定しない。常に1つの正しいJSON値）。
 *   1. 配列                 [ {...}, {...} ]
 *   2. 包んだオブジェクト    { "events": [ {...} ] }（events/items/data/value/values でも可）
 *   3. 1件そのもの           {...}（title か start を持つオブジェクト）
 */
const WRAP_KEYS = ['events', 'items', 'data', 'value', 'values']

function unwrap(json) {
  if (Array.isArray(json)) return json
  if (json && typeof json === 'object') {
    const key = WRAP_KEYS.find((k) => Array.isArray(json[k]))
    if (key) return json[key]
    if ('title' in json || 'subject' in json || 'start' in json) return [json]
    const keys = Object.keys(json).join(', ') || '(空のオブジェクト)'
    throw new Error(
      `GitHubのデータを読み取れません（${WRAP_KEYS.map((k) => `"${k}"`).join('/')} に配列を入れる形も可）。実際のキー: ${keys}`
    )
  }
  throw new Error('GitHubのデータを読み取れません')
}

/** allDayは日付だけでもよい（"2026-09-20"）。時刻付きは、タイムゾーンが無ければUTCとして読む
 * （Outlookの生のGraph応答と同じで、"2026-09-16T04:30:00.0000000" にはタイムゾーンが付いていない） */
function parseDate(value, allDay) {
  if (!value) return null
  const raw = String(value)
  if (allDay && !raw.includes('T')) return new Date(raw + 'T00:00:00')
  const hasZone = /(Z|[+-]\d{2}:\d{2})$/.test(raw)
  const d = new Date(hasZone ? raw : raw + 'Z')
  return isNaN(d.getTime()) ? null : d
}

function toEvent(e, i) {
  const allDay = !!(e.allDay || e.isAllDay)
  const start = parseDate(e.start && e.start.dateTime ? e.start.dateTime : e.start || e.date, allDay)
  const end = parseDate(e.end && e.end.dateTime ? e.end.dateTime : e.end, allDay) || (allDay ? null : start)
  return {
    id: e.id || `github-${i}`,
    title: (e.title || e.subject || '').trim() || '(件名なし)',
    start,
    end,
    allDay,
    cancelled: !!e.cancelled,
    free: !!e.free,
    declined: false,
    location: (e.location && e.location.displayName) || e.location || '',
    organizer: e.organizer || '',
    onlineUrl: e.onlineUrl || '',
    url: e.url || ''
  }
}
