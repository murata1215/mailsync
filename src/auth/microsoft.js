/**
 * Microsoft 365 / Outlook への認証と Microsoft Graph クライアントを提供するモジュール
 *
 * このモジュールは以下の責務を持つ:
 * - OAuth2 認可 URL の生成（ユーザーがブラウザで承認するための URL）
 * - 認可コードからアクセストークン・リフレッシュトークンを取得
 * - トークンの永続化と silent 更新
 * - Microsoft Graph クライアントの生成
 */

const fs = require('fs').promises;
const path = require('path');
const { ConfidentialClientApplication } = require('@azure/msal-node');
const { Client } = require('@microsoft/microsoft-graph-client');

// 認証情報は環境変数から取得
const clientId = process.env.MS_CLIENT_ID;
const clientSecret = process.env.MS_CLIENT_SECRET;
const tenantId = process.env.MS_TENANT_ID || 'common';
const redirectUri = process.env.MS_REDIRECT_URI;

// 必要な Graph API のスコープ
const SCOPES = ['https://graph.microsoft.com/Calendars.ReadWrite'];

// トークンキャッシュとアカウント情報の保存先
const configDir = path.join(__dirname, '..', '..', 'config');
const cacheFile = path.join(configDir, 'msal_token_cache.json');
const accountFile = path.join(configDir, 'microsoft_account.json');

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
 * トークンキャッシュを永続化するための簡易プラグインを作成する
 *
 * MSAL の内部キャッシュを JSON ファイルに読み書きする。
 * キャッシュファイルにはリフレッシュトークンが含まれるため、
 * ファイルアクセス権には十分注意すること。
 * @returns {Object} cachePlugin インスタンス
 */
function createCachePlugin() {
  const beforeCacheAccess = async (cacheContext) => {
    const data = await readFileSafe(cacheFile);
    if (data) {
      cacheContext.tokenCache.deserialize(data);
    }
  };

  const afterCacheAccess = async (cacheContext) => {
    if (cacheContext.cacheHasChanged) {
      await fs.writeFile(cacheFile, cacheContext.tokenCache.serialize(), 'utf-8');
    }
  };

  return { beforeCacheAccess, afterCacheAccess };
}

/**
 * MSAL クライアントを取得する
 * トークンキャッシュはファイルベースで永続化する
 * @returns {ConfidentialClientApplication} MSAL クライアント
 */
function getMsalClient() {
  if (!clientId || !clientSecret || !redirectUri) {
    throw new Error(
      'Microsoft OAuth 設定が不足しています。MS_CLIENT_ID, MS_CLIENT_SECRET, MS_REDIRECT_URI を .env に設定してください。'
    );
  }

  return new ConfidentialClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      clientSecret,
    },
    cache: {
      cachePlugin: createCachePlugin(),
    },
  });
}

/**
 * Microsoft 認可 URL を生成する
 * ユーザーはこの URL をブラウザで開いてアクセス許可を行う
 * @returns {Promise<string>} 認可 URL
 */
async function getMicrosoftAuthUrl() {
  const msalClient = getMsalClient();
  return msalClient.getAuthCodeUrl({
    scopes: SCOPES,
    redirectUri,
    prompt: 'consent', // 同意画面を毎回表示し、リフレッシュトークンを確実に取得する
  });
}

/**
 * 認可コードからトークンを取得し、後続の自動更新に使用するアカウント情報を保存する
 * @param {string} code - コールバックで受け取った認可コード
 * @returns {Promise<Object>} 取得したアカウント情報
 */
async function acquireTokenByMicrosoftCode(code) {
  const msalClient = getMsalClient();

  const response = await msalClient.acquireTokenByCode({
    code,
    scopes: SCOPES,
    redirectUri,
  });

  if (!response.account) {
    throw new Error('Microsoft アカウント情報が取得できませんでした。');
  }

  // アカウント情報を保存（silent 認証で利用）
  await fs.writeFile(
    accountFile,
    JSON.stringify(
      {
        homeAccountId: response.account.homeAccountId,
        username: response.account.username,
        environment: response.account.environment,
      },
      null,
      2
    ),
    'utf-8'
  );

  return response.account;
}

/**
 * Microsoft Graph 用のアクセストークンを取得する
 * 保存されたリフレッシュトークンを使い、silent に更新する
 * @returns {Promise<string>} アクセストークン
 */
async function getMicrosoftAccessToken() {
  const msalClient = getMsalClient();

  const accountData = await readFileSafe(accountFile);
  if (!accountData) {
    throw new Error(
      'Microsoft アカウントが未設定です。まず /auth/microsoft にアクセスして認証を行ってください。'
    );
  }

  const savedAccount = JSON.parse(accountData);
  // キャッシュ内から保存したアカウントを復元
  const accounts = await msalClient.getTokenCache().getAllAccounts();
  const account = accounts.find((a) => a.homeAccountId === savedAccount.homeAccountId);

  if (!account) {
    throw new Error(
      'Microsoft トークンキャッシュに該当アカウントが見つかりません。再認証が必要です。'
    );
  }

  const response = await msalClient.acquireTokenSilent({
    account,
    scopes: SCOPES,
  });

  return response.accessToken;
}

/**
 * Microsoft Graph クライアントを取得する
 * @returns {Promise<Client>} Microsoft Graph クライアント
 */
async function getMicrosoftGraphClient() {
  const accessToken = await getMicrosoftAccessToken();

  return Client.init({
    authProvider: {
      /**
       * Graph クライアントが呼び出すたびにアクセストークンを返す
       * @param {Function} done - コールバック (error, token)
       */
      getAccessToken: (done) => {
        done(null, accessToken);
      },
    },
  });
}

module.exports = {
  getMicrosoftAuthUrl,
  acquireTokenByMicrosoftCode,
  getMicrosoftGraphClient,
  getMicrosoftAccessToken,
};
