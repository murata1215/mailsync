/**
 * Outlook と Google カレンダーの双方向同期を実行するモジュール
 *
 * このモジュールは以下の責務を持つ:
 * - 同期対象期間を決定
 * - Microsoft Graph API と Google Calendar API からイベントを取得
 * - 既存のマッピングとハッシュ照合でイベントを紐付け
 * - 未紐付けイベントを相手側に作成
 * - 両方に存在するイベントの変更を競合解決ルールに従い反映
 */

const { getMicrosoftGraphClient } = require('../auth/microsoft');
const { getGoogleCalendarClient } = require('../auth/google');
const db = require('../database/syncState');
const mapper = require('./eventMapper');
const logger = require('../logger');

/**
 * 同期対象の期間を現在時刻から算出する
 * 環境変数 SYNC_WINDOW_DAYS_PAST / SYNC_WINDOW_DAYS_FUTURE で調整可能
 * @returns {{start: Date, end: Date}} 同期開始日時と終了日時
 */
function getSyncWindow() {
  const now = new Date();
  const pastDays = parseInt(process.env.SYNC_WINDOW_DAYS_PAST || '30', 10);
  const futureDays = parseInt(process.env.SYNC_WINDOW_DAYS_FUTURE || '365', 10);

  const start = new Date(now);
  start.setDate(start.getDate() - pastDays);
  const end = new Date(now);
  end.setDate(end.getDate() + futureDays);

  return { start, end };
}

/**
 * Microsoft Graph から指定区間のイベントを取得する
 * calendarView を使用することで、繰り返し予定の個別インスタンスも取得できる
 * @param {Object} graphClient - Microsoft Graph クライアント
 * @param {Date} start - 開始日時
 * @param {Date} end - 終了日時
 * @returns {Promise<Array<Object>>} Outlook イベントの配列
 */
async function fetchOutlookEvents(graphClient, start, end) {
  const events = [];
  let response = await graphClient
    .api('/me/calendarView')
    .query({
      startDateTime: start.toISOString(),
      endDateTime: end.toISOString(),
      '$top': 500,
    })
    .get();

  events.push(...response.value);

  // ページネーションに対応
  while (response['@odata.nextLink']) {
    response = await graphClient.api(response['@odata.nextLink']).get();
    events.push(...response.value);
  }

  return events;
}

/**
 * Google Calendar API から指定区間のイベントを取得する
 * singleEvents=true を指定し、繰り返し予定を展開して取得する
 * @param {Object} calendarClient - Google Calendar API クライアント
 * @param {string} calendarId - カレンダー ID
 * @param {Date} start - 開始日時
 * @param {Date} end - 終了日時
 * @returns {Promise<Array<Object>>} Google イベントの配列
 */
async function fetchGoogleEvents(calendarClient, calendarId, start, end) {
  const events = [];
  let pageToken = null;

  do {
    const response = await calendarClient.events.list({
      calendarId,
      timeMin: start.toISOString(),
      timeMax: end.toISOString(),
      singleEvents: true,
      maxResults: 2500,
      pageToken: pageToken || undefined,
    });

    events.push(...(response.data.items || []));
    pageToken = response.data.nextPageToken || null;
  } while (pageToken);

  return events;
}

/**
 * Outlook イベントを新規作成する
 * @param {Object} graphClient - Microsoft Graph クライアント
 * @param {Object} payload - Outlook イベント作成ペイロード
 * @returns {Promise<Object>} 作成された Outlook イベント
 */
async function createOutlookEvent(graphClient, payload) {
  return graphClient.api('/me/events').create(payload);
}

/**
 * Outlook イベントを更新する
 * @param {Object} graphClient - Microsoft Graph クライアント
 * @param {string} eventId - 更新対象の Outlook イベント ID
 * @param {Object} payload - 更新ペイロード
 * @returns {Promise<Object>} 更新後の Outlook イベント
 */
async function updateOutlookEvent(graphClient, eventId, payload) {
  return graphClient.api(`/me/events/${eventId}`).update(payload);
}

/**
 * Google Calendar イベントを新規作成する
 * @param {Object} calendarClient - Google Calendar API クライアント
 * @param {string} calendarId - カレンダー ID
 * @param {Object} payload - Google イベント作成ペイロード
 * @returns {Promise<Object>} 作成された Google イベント
 */
async function createGoogleEvent(calendarClient, calendarId, payload) {
  const response = await calendarClient.events.insert({
    calendarId,
    resource: payload,
  });
  return response.data;
}

/**
 * Google Calendar イベントを更新する
 * @param {Object} calendarClient - Google Calendar API クライアント
 * @param {string} calendarId - カレンダー ID
 * @param {string} eventId - 更新対象の Google イベント ID
 * @param {Object} payload - 更新ペイロード
 * @returns {Promise<Object>} 更新後の Google イベント
 */
async function updateGoogleEvent(calendarClient, calendarId, eventId, payload) {
  const response = await calendarClient.events.update({
    calendarId,
    eventId,
    resource: payload,
  });
  return response.data;
}

/**
 * マッピング済みの Outlook/Google イベントペアに対し、変更の有無を確認して同期を行う
 * 両方に変更があった場合は「最終更新時刻が新しい方」を優先する（last-modified-wins）
 * @param {Object} mapping - DB に保存されたマッピングレコード
 * @param {Object} outlookEvent - Outlook イベント
 * @param {Object} googleEvent - Google イベント
 * @param {Object} graphClient - Microsoft Graph クライアント
 * @param {Object} calendarClient - Google Calendar API クライアント
 * @param {string} calendarId - Google カレンダー ID
 * @returns {Promise<{action: string}>} 実行したアクション識別子
 */
async function resolvePair(
  mapping,
  outlookEvent,
  googleEvent,
  graphClient,
  calendarClient,
  calendarId
) {
  // 各イベントの最終更新時刻を取得
  const oTime = new Date(outlookEvent.lastModifiedDateTime || '1970-01-01');
  const gTime = new Date(googleEvent.updated || '1970-01-01');

  // 前回同期時に記録した最終更新時刻
  const mOTime = new Date(mapping.outlook_updated || '1970-01-01');
  const mGTime = new Date(mapping.google_updated || '1970-01-01');

  const oChanged = oTime > mOTime;
  const gChanged = gTime > mGTime;

  if (!oChanged && !gChanged) {
    return { action: 'no_change' };
  }

  let action;
  let updatedOutlook = outlookEvent;
  let updatedGoogle = googleEvent;

  if (oChanged && !gChanged) {
    // Outlook 側のみ変更あり → Google へ反映
    const payload = mapper.buildGoogleEvent(outlookEvent);
    updatedGoogle = await updateGoogleEvent(
      calendarClient,
      calendarId,
      googleEvent.id,
      payload
    );
    action = 'outlook_to_google';
  } else if (gChanged && !oChanged) {
    // Google 側のみ変更あり → Outlook へ反映
    const payload = mapper.buildOutlookEvent(googleEvent);
    updatedOutlook = await updateOutlookEvent(graphClient, outlookEvent.id, payload);
    action = 'google_to_outlook';
  } else {
    // 両方に変更あり → 最終更新時刻が新しい方を優先
    if (oTime >= gTime) {
      const payload = mapper.buildGoogleEvent(outlookEvent);
      updatedGoogle = await updateGoogleEvent(
        calendarClient,
        calendarId,
        googleEvent.id,
        payload
      );
      action = 'conflict_outlook_wins';
    } else {
      const payload = mapper.buildOutlookEvent(googleEvent);
      updatedOutlook = await updateOutlookEvent(graphClient, outlookEvent.id, payload);
      action = 'conflict_google_wins';
    }
  }

  // マッピングテーブルを更新し、次回の同期で同一イベントの変更を誤検知しないようにする
  await db.updateMapping(mapping.id, {
    outlookUpdated: updatedOutlook.lastModifiedDateTime,
    googleUpdated: updatedGoogle.updated,
    outlookEtag: updatedOutlook['@odata.etag'] || null,
    googleEtag: updatedGoogle.etag || null,
  });

  return { action };
}

/**
 * 双方向カレンダー同期を実行する
 * 1. 両カレンダーからイベント取得
 * 2. 既存マッピングとハッシュ照合で対応関係を解決
 * 3. 未紐付けイベントを相手側に作成
 * 4. 紐付け済みイベントの変更を反映
 * @returns {Promise<Object>} 同期結果サマリー
 */
async function performSync() {
  const runId = await db.createSyncRun(new Date(), 'running');
  logger.info('カレンダー同期を開始します');

  try {
    const { start, end } = getSyncWindow();
    const graphClient = await getMicrosoftGraphClient();
    const calendarClient = await getGoogleCalendarClient();
    const calendarId = process.env.GOOGLE_CALENDAR_ID || 'primary';

    // 並列で両カレンダーのイベントを取得
    const [outlookEvents, googleEvents] = await Promise.all([
      fetchOutlookEvents(graphClient, start, end),
      fetchGoogleEvents(calendarClient, calendarId, start, end),
    ]);

    logger.info(
      `Outlook: ${outlookEvents.length} 件、Google: ${googleEvents.length} 件のイベントを取得しました`
    );

    const mappings = await db.getAllMappings();
    const outlookById = new Map(outlookEvents.map((e) => [e.id, e]));
    const googleById = new Map(googleEvents.map((e) => [e.id, e]));

    const matchedOutlookIds = new Set();
    const matchedGoogleIds = new Set();
    const pairs = [];

    // 1. 既存マッピングに基づいてイベントを紐付ける
    for (const mapping of mappings) {
      const o = mapping.outlook_id ? outlookById.get(mapping.outlook_id) : null;
      const g = mapping.google_id ? googleById.get(mapping.google_id) : null;

      if (o && g) {
        pairs.push({ mapping, outlookEvent: o, googleEvent: g });
        matchedOutlookIds.add(o.id);
        matchedGoogleIds.add(g.id);
      } else if (!o && !g) {
        // 両方のイベントが削除されている場合はマッピングを削除
        await db.deleteMapping(mapping.id);
      }
      // 片方だけ存在しない場合は、本バージョンでは削除同期を行わない
      // ユーザーが手動で削除した場合の自動伝播は今後の改善課題
    }

    // 2. ハッシュ照合で既存の対応イベントを見つけ、マッピングを新規作成
    const outlookHashMap = new Map();
    for (const o of outlookEvents) {
      if (matchedOutlookIds.has(o.id)) continue;
      const hash = mapper.eventHash(mapper.normalizeOutlookEvent(o));
      outlookHashMap.set(hash, o);
    }

    const googleHashMap = new Map();
    for (const g of googleEvents) {
      if (matchedGoogleIds.has(g.id)) continue;
      const hash = mapper.eventHash(mapper.normalizeGoogleEvent(g));
      googleHashMap.set(hash, g);
    }

    for (const [hash, o] of outlookHashMap) {
      const g = googleHashMap.get(hash);
      if (g) {
        // 内容が一致する未紐付けイベントをマッピングする
        await db.createMapping({
          outlookId: o.id,
          googleId: g.id,
          googleCalendarId: calendarId,
          outlookUpdated: o.lastModifiedDateTime,
          googleUpdated: g.updated,
        });
        matchedOutlookIds.add(o.id);
        matchedGoogleIds.add(g.id);
        const newMapping = await db.findByOutlookId(o.id);
        pairs.push({ mapping: newMapping, outlookEvent: o, googleEvent: g });
      }
    }

    // カウンターの初期化
    let created = 0;
    let updated = 0;
    let unchanged = 0;

    // 3. Outlook に存在し Google に存在しないイベントを Google 側に作成
    for (const o of outlookEvents) {
      if (matchedOutlookIds.has(o.id)) continue;
      const payload = mapper.buildGoogleEvent(o);
      const createdGoogle = await createGoogleEvent(calendarClient, calendarId, payload);
      await db.createMapping({
        outlookId: o.id,
        googleId: createdGoogle.id,
        googleCalendarId: calendarId,
        outlookUpdated: o.lastModifiedDateTime,
        googleUpdated: createdGoogle.updated,
      });
      matchedOutlookIds.add(o.id);
      matchedGoogleIds.add(createdGoogle.id);
      created++;
    }

    // 4. Google に存在し Outlook に存在しないイベントを Outlook 側に作成
    for (const g of googleEvents) {
      if (matchedGoogleIds.has(g.id)) continue;
      const payload = mapper.buildOutlookEvent(g);
      const createdOutlook = await createOutlookEvent(graphClient, payload);
      await db.createMapping({
        outlookId: createdOutlook.id,
        googleId: g.id,
        googleCalendarId: calendarId,
        outlookUpdated: createdOutlook.lastModifiedDateTime,
        googleUpdated: g.updated,
      });
      matchedGoogleIds.add(g.id);
      matchedOutlookIds.add(createdOutlook.id);
      created++;
    }

    // 5. 紐付け済みイベントの変更を反映
    for (const pair of pairs) {
      const result = await resolvePair(
        pair.mapping,
        pair.outlookEvent,
        pair.googleEvent,
        graphClient,
        calendarClient,
        calendarId
      );

      if (result.action === 'no_change') {
        unchanged++;
      } else {
        updated++;
      }
    }

    const summary = {
      outlookEvents: outlookEvents.length,
      googleEvents: googleEvents.length,
      created,
      updated,
      unchanged,
    };

    await db.finishSyncRun(runId, 'success', JSON.stringify(summary));
    logger.info(`カレンダー同期が完了しました: ${JSON.stringify(summary)}`);
    return summary;
  } catch (err) {
    logger.error(`同期実行中にエラーが発生しました: ${err.message}`);
    await db.finishSyncRun(runId, 'error', err.message);
    throw err;
  }
}

module.exports = {
  performSync,
  getSyncWindow,
  fetchOutlookEvents,
  fetchGoogleEvents,
  createOutlookEvent,
  updateOutlookEvent,
  createGoogleEvent,
  updateGoogleEvent,
};
