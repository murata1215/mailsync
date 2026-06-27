/**
 * カレンダー同期の状態を SQLite で管理するモジュール
 *
 * このモジュールは以下の責務を持つ:
 * - イベント間の対応関係（Outlook イベント ID ↔ Google イベント ID）を永続化
 * - 同期実行履歴を保存
 * - 各イベントの最終更新時刻を記録し、変更検知に利用
 */

const sqlite3 = require('sqlite3');
const path = require('path');
const fs = require('fs');

// 環境変数で DB パスを指定。未指定時はプロジェクト内の config/sync.db を使用
const dbPath = process.env.DB_PATH || path.join(__dirname, '..', '..', 'config', 'sync.db');

// DB 配置ディレクトリが存在しなければ作成
const dbDir = path.dirname(dbPath);
if (!fs.existsSync(dbDir)) {
  fs.mkdirSync(dbDir, { recursive: true });
}

// SQLite データベース接続を作成（PROMISE ラッパーではないため、下記でラップする）
const db = new sqlite3.Database(dbPath, sqlite3.OPEN_READWRITE | sqlite3.OPEN_CREATE);

// SQL 実行を Promise 化したユーティリティ
const run = (sql, params = []) => {
  return new Promise((resolve, reject) => {
    db.run(sql, params, function (err) {
      if (err) reject(err);
      else resolve({ lastID: this.lastID, changes: this.changes });
    });
  });
};

const all = (sql, params = []) => {
  return new Promise((resolve, reject) => {
    db.all(sql, params, (err, rows) => {
      if (err) reject(err);
      else resolve(rows);
    });
  });
};

const get = (sql, params = []) => {
  return new Promise((resolve, reject) => {
    db.get(sql, params, (err, row) => {
      if (err) reject(err);
      else resolve(row);
    });
  });
};

/**
 * データベースのテーブルを初期化する
 *
 * event_mappings: 双方向同期対象の Outlook/Google イベントの対応と最終更新時刻
 * sync_runs: 同期実行の履歴
 */
async function initDatabase() {
  await run(`
    CREATE TABLE IF NOT EXISTS event_mappings (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      outlook_id TEXT UNIQUE,
      google_id TEXT UNIQUE,
      google_calendar_id TEXT,
      outlook_etag TEXT,
      google_etag TEXT,
      outlook_updated TEXT,
      google_updated TEXT,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    )
  `);

  await run(`
    CREATE TABLE IF NOT EXISTS sync_runs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      started_at TEXT NOT NULL,
      finished_at TEXT,
      status TEXT NOT NULL,
      details TEXT
    )
  `);
}

/**
 * 全てのイベント対応関係を取得する
 * @returns {Promise<Array<Object>>} マッピングレコードの配列
 */
async function getAllMappings() {
  return all('SELECT * FROM event_mappings');
}

/**
 * Outlook イベント ID でマッピングを検索する
 * @param {string} outlookId - Outlook イベント ID
 * @returns {Promise<Object|undefined>} マッピングレコード
 */
async function findByOutlookId(outlookId) {
  return get('SELECT * FROM event_mappings WHERE outlook_id = ?', [outlookId]);
}

/**
 * Google イベント ID でマッピングを検索する
 * @param {string} googleId - Google イベント ID
 * @returns {Promise<Object|undefined>} マッピングレコード
 */
async function findByGoogleId(googleId) {
  return get('SELECT * FROM event_mappings WHERE google_id = ?', [googleId]);
}

/**
 * 新しいイベント対応関係を作成する
 * @param {Object} mapping - マッピング情報
 * @param {string} [mapping.outlookId] - Outlook イベント ID
 * @param {string} [mapping.googleId] - Google イベント ID
 * @param {string} [mapping.googleCalendarId] - Google カレンダー ID
 * @param {string} [mapping.outlookEtag] - Outlook etag
 * @param {string} [mapping.googleEtag] - Google etag
 * @param {string} [mapping.outlookUpdated] - Outlook 最終更新時刻
 * @param {string} [mapping.googleUpdated] - Google 最終更新時刻
 * @returns {Promise<number>} 作成されたレコードの ID
 */
async function createMapping(mapping) {
  const now = new Date().toISOString();
  const result = await run(
    `INSERT INTO event_mappings
     (outlook_id, google_id, google_calendar_id, outlook_etag, google_etag,
      outlook_updated, google_updated, created_at, updated_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
    [
      mapping.outlookId || null,
      mapping.googleId || null,
      mapping.googleCalendarId || null,
      mapping.outlookEtag || null,
      mapping.googleEtag || null,
      mapping.outlookUpdated || null,
      mapping.googleUpdated || null,
      now,
      now,
    ]
  );
  return result.lastID;
}

/**
 * 既存のイベント対応関係を更新する
 * @param {number} id - マッピングレコードの ID
 * @param {Object} updates - 更新するフィールド
 * @returns {Promise<void>}
 */
async function updateMapping(id, updates) {
  const now = new Date().toISOString();
  const fields = [];
  const values = [];

  if (updates.outlookId !== undefined) {
    fields.push('outlook_id = ?');
    values.push(updates.outlookId || null);
  }
  if (updates.googleId !== undefined) {
    fields.push('google_id = ?');
    values.push(updates.googleId || null);
  }
  if (updates.googleCalendarId !== undefined) {
    fields.push('google_calendar_id = ?');
    values.push(updates.googleCalendarId || null);
  }
  if (updates.outlookEtag !== undefined) {
    fields.push('outlook_etag = ?');
    values.push(updates.outlookEtag || null);
  }
  if (updates.googleEtag !== undefined) {
    fields.push('google_etag = ?');
    values.push(updates.googleEtag || null);
  }
  if (updates.outlookUpdated !== undefined) {
    fields.push('outlook_updated = ?');
    values.push(updates.outlookUpdated || null);
  }
  if (updates.googleUpdated !== undefined) {
    fields.push('google_updated = ?');
    values.push(updates.googleUpdated || null);
  }

  if (fields.length === 0) return;

  fields.push('updated_at = ?');
  values.push(now);
  values.push(id);

  await run(`UPDATE event_mappings SET ${fields.join(', ')} WHERE id = ?`, values);
}

/**
 * マッピングレコードを削除する
 * @param {number} id - マッピングレコードの ID
 * @returns {Promise<void>}
 */
async function deleteMapping(id) {
  await run('DELETE FROM event_mappings WHERE id = ?', [id]);
}

/**
 * 同期実行履歴を作成する
 * @param {Date} startedAt - 開始時刻
 * @param {string} status - 実行状態
 * @param {string} [details] - 詳細情報
 * @returns {Promise<number>} 作成された履歴の ID
 */
async function createSyncRun(startedAt, status, details) {
  const result = await run(
    'INSERT INTO sync_runs (started_at, status, details) VALUES (?, ?, ?)',
    [startedAt.toISOString(), status, details || null]
  );
  return result.lastID;
}

/**
 * 同期実行履歴を完了状態に更新する
 * @param {number} id - 履歴レコードの ID
 * @param {string} status - 完了状態
 * @param {string} [details] - 詳細情報
 * @returns {Promise<void>}
 */
async function finishSyncRun(id, status, details) {
  await run(
    'UPDATE sync_runs SET finished_at = ?, status = ?, details = ? WHERE id = ?',
    [new Date().toISOString(), status, details || null, id]
  );
}

/**
 * 最新の同期実行履歴を取得する
 * @returns {Promise<Object|undefined>} 最新の履歴レコード
 */
async function getLatestSyncRun() {
  return get('SELECT * FROM sync_runs ORDER BY started_at DESC LIMIT 1');
}

module.exports = {
  initDatabase,
  getAllMappings,
  findByOutlookId,
  findByGoogleId,
  createMapping,
  updateMapping,
  deleteMapping,
  createSyncRun,
  finishSyncRun,
  getLatestSyncRun,
};
