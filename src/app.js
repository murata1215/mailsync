/**
 * カレンダー同期サーバーのエントリーポイント
 *
 * このサーバーは以下の責務を持つ:
 * - 1 時間ごとのカレンダー同期を node-cron でスケジュール実行
 * - 手動同期用の API エンドポイントを提供
 * - OAuth 認証フロー（Microsoft / Google）のコールバックを受け入れ
 * - 同期ステータスと認証状態の簡易表示
 */

require('dotenv').config();

const express = require('express');
const cron = require('node-cron');

const db = require('./database/syncState');
const logger = require('./logger');
const { performSync } = require('./sync/calendarSync');
const microsoftAuth = require('./auth/microsoft');
const googleAuth = require('./auth/google');

const app = express();
const port = process.env.PORT || 3000;

// JSON ボディを解析
app.use(express.json());

/**
 * 認証状態と最後の同期実行状態を取得する
 * @returns {Promise<Object>} ステータス情報
 */
async function getStatus() {
  const lastRun = await db.getLatestSyncRun();
  const config = {
    port,
    syncWindowPast: process.env.SYNC_WINDOW_DAYS_PAST || '30',
    syncWindowFuture: process.env.SYNC_WINDOW_DAYS_FUTURE || '365',
    cronSchedule: process.env.CRON_SCHEDULE || '0 * * * *',
    googleCalendarId: process.env.GOOGLE_CALENDAR_ID || 'primary',
  };
  return { lastRun, config };
}

/**
 * トップページ：認証リンクと同期ステータスを表示する簡易画面
 */
app.get('/', async (req, res) => {
  try {
    const status = await getStatus();
    res.send(`
      <h1>Calendar Sync Server</h1>
      <p>ポート: ${status.config.port}</p>
      <p>同期スケジュール: ${status.config.cronSchedule}</p>
      <p>同期期間: 過去 ${status.config.syncWindowPast} 日 〜 未来 ${status.config.syncWindowFuture} 日</p>
      <p>最終同期: ${status.lastRun ? `${status.lastRun.status} (${status.lastRun.started_at})` : '未実行'}</p>
      <ul>
        <li><a href="/auth/microsoft">Microsoft 365 認証</a></li>
        <li><a href="/auth/google">Google 認証</a></li>
        <li><form method="post" action="/sync" style="display:inline"><button type="submit">今すぐ同期</button></form></li>
        <li><a href="/status">ステータス JSON</a></li>
      </ul>
    `);
  } catch (err) {
    logger.error(`トップページ表示中にエラー: ${err.message}`);
    res.status(500).send('ステータスの取得に失敗しました');
  }
});

/**
 * ステータス JSON エンドポイント
 */
app.get('/status', async (req, res) => {
  try {
    const status = await getStatus();
    res.json(status);
  } catch (err) {
    logger.error(`ステータス取得中にエラー: ${err.message}`);
    res.status(500).json({ error: err.message });
  }
});

/**
 * Microsoft 認証開始：ユーザーを Microsoft ログイン画面へリダイレクト
 */
app.get('/auth/microsoft', async (req, res) => {
  try {
    const url = await microsoftAuth.getMicrosoftAuthUrl();
    res.redirect(url);
  } catch (err) {
    logger.error(`Microsoft 認可 URL 生成中にエラー: ${err.message}`);
    res.status(500).send(`Microsoft 認証の開始に失敗しました: ${err.message}`);
  }
});

/**
 * Microsoft 認証コールバック：認可コードをトークンに交換
 */
app.get('/auth/microsoft/callback', async (req, res) => {
  try {
    const code = req.query.code;
    if (!code) {
      return res.status(400).send('認可コードが見つかりません');
    }
    await microsoftAuth.acquireTokenByMicrosoftCode(code);
    res.redirect('/');
  } catch (err) {
    logger.error(`Microsoft トークン取得中にエラー: ${err.message}`);
    res.status(500).send(`Microsoft 認証に失敗しました: ${err.message}`);
  }
});

/**
 * Google 認証開始：ユーザーを Google ログイン画面へリダイレクト
 */
app.get('/auth/google', async (req, res) => {
  try {
    const url = await googleAuth.getGoogleAuthUrl();
    res.redirect(url);
  } catch (err) {
    logger.error(`Google 認可 URL 生成中にエラー: ${err.message}`);
    res.status(500).send(`Google 認証の開始に失敗しました: ${err.message}`);
  }
});

/**
 * Google 認証コールバック：認可コードをトークンに交換
 */
app.get('/auth/google/callback', async (req, res) => {
  try {
    const code = req.query.code;
    if (!code) {
      return res.status(400).send('認可コードが見つかりません');
    }
    await googleAuth.acquireTokenByGoogleCode(code);
    res.redirect('/');
  } catch (err) {
    logger.error(`Google トークン取得中にエラー: ${err.message}`);
    res.status(500).send(`Google 認証に失敗しました: ${err.message}`);
  }
});

/**
 * 手動同期エンドポイント
 * 即座に 202 Accepted を返し、バックグラウンドで同期を実行する
 */
app.post('/sync', async (req, res) => {
  res.status(202).json({ message: '同期を開始しました' });

  // レスポンスを返した後に非同期で同期を実行
  try {
    await performSync();
  } catch (err) {
    logger.error(`手動同期実行中にエラー: ${err.message}`);
  }
});

/**
 * 同期ジョブを実行するラッパー
 * エラー発生時もスケジュールを継続させるため、例外をキャッチしてログに記録する
 */
async function runScheduledSync() {
  try {
    await performSync();
  } catch (err) {
    logger.error(`定期同期実行中にエラー: ${err.message}`);
  }
}

/**
 * アプリケーションを起動する
 */
async function main() {
  // データベース初期化
  await db.initDatabase();
  logger.info('データベースを初期化しました');

  // 定期同期スケジュールを設定（デフォルトは毎時 0 分）
  const cronSchedule = process.env.CRON_SCHEDULE || '0 * * * *';
  if (!cron.validate(cronSchedule)) {
    throw new Error(`無効な CRON スケジュールです: ${cronSchedule}`);
  }
  cron.schedule(cronSchedule, runScheduledSync);
  logger.info(`定期同期をスケジュールしました: ${cronSchedule}`);

  // HTTP サーバー起動
  app.listen(port, () => {
    logger.info(`Calendar Sync Server がポート ${port} で起動しました`);
  });
}

main().catch((err) => {
  logger.error(`サーバー起動に失敗しました: ${err.message}`);
  process.exit(1);
});

module.exports = { app };
