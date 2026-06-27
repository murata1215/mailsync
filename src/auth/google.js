/**
 * Google Calendar への認証とクライアントを提供するモジュール
 *
 * このモジュールは以下の責務を持つ:
 * - OAuth2 認可 URL の生成（ユーザーがブラウザで承認するための URL）
 * - 認可コードからアクセストークン・リフレッシュトークンを取得
 * - トークンの永続化と自動更新
 * - Google Calendar API クライアントの生成
 */

const fs = require('fs').promises;
const path = require('path');
const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

// 環境変数から認証情報を取得
const clientId = process.env.GOOGLE_CLIENT_ID;
const clientSecret = process.env.GOOGLE_CLIENT_SECRET;
const redirectUri = process.env.GOOGLE_REDIRECT_URI;

// 必要な Google Calendar API のスコープ
const SCOPES = ['https://www.googleapis.com/auth/calendar'];

// トークン保存先
const configDir = path.join(__dirname, '..', '..', 'config');
const tokenFile = path.join(configDir, 'google_tokens.json');

/**
 * OAuth2Client インスタンスを取得する
 * @returns {OAuth2Client} OAuth2 クライアント
 */
function getOAuth2Client() {
  if (!clientId || !clientSecret || !redirectUri) {
    throw new Error(
      'Google OAuth 設定が不足しています。GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REDIRECT_URI を .env に設定してください。'
    );
  }
  return new OAuth2Client(clientId, clientSecret, redirectUri);
}

/**
 * ファイルからテキストを読み込む（ファイルが存在しない場合は null）
 * @param {string} filePath - 読み込むファイルのパス
 * @returns {Promise<string|null>} ファイル内容または null
 */
async function readFileSafe(filePath) {
  try {
    return await fs.readFile(filePath, 'utf-8');
  } catch (err) {
    if (err.code === 'ENOENT') return null;
    throw err;
  }
}

/**
 * Google 認可 URL を生成する
 * ユーザーはこの URL をブラウザで開いてアクセス許可を行う
 * @returns {Promise<string>} 認可 URL
 */
async function getGoogleAuthUrl() {
  const oauth2Client = getOAuth2Client();
  return oauth2Client.generateAuthUrl({
    access_type: 'offline', // リフレッシュトークンを取得するために必須
    prompt: 'consent',      // 同意画面を毎回表示し、リフレッシュトークンを確実に取得する
    scope: SCOPES,
  });
}

/**
 * 認可コードからトークンを取得し、ファイルに保存する
 * @param {string} code - コールバックで受け取った認可コード
 * @returns {Promise<Object>} 取得したトークン情報
 */
async function acquireTokenByGoogleCode(code) {
  const oauth2Client = getOAuth2Client();
  const { tokens } = await oauth2Client.getToken(code);

  if (!tokens.refresh_token) {
    throw new Error(
      'Google のリフレッシュトークンが取得できませんでした。既に許可済みの場合は、Google アカウントの権限を解除して再試行してください。'
    );
  }

  await fs.writeFile(tokenFile, JSON.stringify(tokens, null, 2), 'utf-8');
  return tokens;
}

/**
 * 保存されたトークンを読み込み、必要に応じて自動更新する Google Calendar クライアントを取得する
 * @returns {Promise<Object>} Google Calendar API クライアント
 */
async function getGoogleCalendarClient() {
  const oauth2Client = getOAuth2Client();

  const tokenData = await readFileSafe(tokenFile);
  if (!tokenData) {
    throw new Error(
      'Google アカウントが未設定です。まず /auth/google にアクセスして認証を行ってください。'
    );
  }

  const tokens = JSON.parse(tokenData);
  oauth2Client.setCredentials(tokens);

  // getAccessToken() はアクセストークンが期限切れの場合に自動でリフレッシュする。
  // リフレッシュ後の credentials に含まれる新しいアクセストークンを永続化し、
  // 次回以降の利用に備える。
  await oauth2Client.getAccessToken();
  await fs.writeFile(
    tokenFile,
    JSON.stringify(oauth2Client.credentials, null, 2),
    'utf-8'
  );

  return google.calendar({ version: 'v3', auth: oauth2Client });
}

module.exports = {
  getGoogleAuthUrl,
  acquireTokenByGoogleCode,
  getGoogleCalendarClient,
};
