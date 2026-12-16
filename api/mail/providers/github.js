/**
 * GitHub（ダッシュボードの保存先リポジトリ）から読み込む取得元（読み込み専用）。
 *
 * ダッシュボードの「設定 > データ > GitHub」で接続したリポジトリの、保存フォルダ
 * （既定は dashboard）の下にある「名前」のフォルダから mail.enc.json を読む。
 *
 *   data リポジトリ / dashboard / <名前> / mail.enc.json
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
export const FILE = 'mail.enc.json'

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

export async function messages(account, { since }) {
  const raw = await readList(account)
  return raw
    .map(toMail)
    .filter((e) => e.receivedAt)
    .filter((e) => e.receivedAt >= since)
}

/**
 * 2通りの書き方を受け付ける（NDJSONは想定しない。常に1つの正しいJSON値）。
 *   1. 配列                 [ {...}, {...} ]
 *   2. 包んだオブジェクト    { "mails": [ {...} ] }（mails/events/items/data/value/values でも可）
 *   3. 1件そのもの           {...}（subject か receivedAt を持つオブジェクト）
 */
const WRAP_KEYS = ['mails', 'events', 'items', 'data', 'value', 'values']

function unwrap(json) {
  if (Array.isArray(json)) return json
  if (json && typeof json === 'object') {
    const key = WRAP_KEYS.find((k) => Array.isArray(json[k]))
    if (key) return json[key]
    if ('subject' in json || 'title' in json || 'receivedAt' in json) return [json]
    const keys = Object.keys(json).join(', ') || '(空のオブジェクト)'
    throw new Error(
      `GitHubのデータを読み取れません（${WRAP_KEYS.map((k) => `"${k}"`).join('/')} に配列を入れる形も可）。実際のキー: ${keys}`
    )
  }
  throw new Error('GitHubのデータを読み取れません')
}

/** タイムゾーンの表記が無ければUTCとして読む（Outlookの生のGraph応答と揃える） */
function parseDate(value) {
  if (!value) return null
  const raw = String(value)
  const hasZone = /(Z|[+-]\d{2}:\d{2})$/.test(raw)
  const d = new Date(hasZone ? raw : raw + 'Z')
  return isNaN(d.getTime()) ? null : d
}

function toMail(e, i) {
  return {
    id: e.id || `github-${i}`,
    subject: (e.subject || e.title || '').trim() || '(件名なし)',
    from: e.from || e.sender || '',
    receivedAt: parseDate(e.receivedAt || e.receivedDateTime || e.date),
    isRead: e.isRead !== false,
    preview: e.preview || e.bodyPreview || '',
    url: e.url || e.webLink || ''
  }
}
