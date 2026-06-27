/**
 * Outlook イベントと Google イベントの相互変換を行うモジュール
 *
 * このモジュールは以下の責務を持つ:
 * - Outlook イベントを Google Calendar 形式に変換
 * - Google イベントを Outlook 形式に変換
 * - 重複検知のための正規化とハッシュを生成
 */

/**
 * Outlook イベントを正規化し、比較可能な形にする
 * @param {Object} outlook - Microsoft Graph イベントオブジェクト
 * @returns {Object} 正規化されたイベント情報
 */
function normalizeOutlookEvent(outlook) {
  const isAllDay = outlook.isAllDay === true;
  return {
    subject: (outlook.subject || '').trim().toLowerCase(),
    start: isAllDay ? outlook.start?.date : outlook.start?.dateTime,
    end: isAllDay ? outlook.end?.date : outlook.end?.dateTime,
    isAllDay,
    location: (outlook.location?.displayName || '').trim().toLowerCase(),
  };
}

/**
 * Google イベントを正規化し、比較可能な形にする
 * @param {Object} google - Google Calendar イベントオブジェクト
 * @returns {Object} 正規化されたイベント情報
 */
function normalizeGoogleEvent(google) {
  // Google では終日予定の場合 start.date が存在する
  const isAllDay = !!google.start?.date;
  return {
    subject: (google.summary || '').trim().toLowerCase(),
    start: isAllDay ? google.start?.date : google.start?.dateTime,
    end: isAllDay ? google.end?.date : google.end?.dateTime,
    isAllDay,
    location: (google.location || '').trim().toLowerCase(),
  };
}

/**
 * イベントの内容から重複検知用のハッシュを生成する
 * タイトル、開始/終了時刻、終日フラグ、場所を組み合わせる
 * @param {Object} normalized - 正規化されたイベント情報
 * @returns {string} ハッシュ文字列
 */
function eventHash(normalized) {
  return `${normalized.subject}|${normalized.start}|${normalized.end}|${normalized.isAllDay}|${normalized.location}`;
}

/**
 * Outlook イベントから Google イベント作成用のペイロードを生成する
 * @param {Object} outlook - Microsoft Graph イベントオブジェクト
 * @returns {Object} Google Calendar イベント作成/更新用のペイロード
 */
function buildGoogleEvent(outlook) {
  const isAllDay = outlook.isAllDay === true;
  const event = {
    summary: outlook.subject || '(no title)',
    description: outlook.bodyPreview || outlook.body?.content || '',
    location: outlook.location?.displayName || '',
  };

  if (isAllDay) {
    // 終日予定は date フィールドを使用する
    event.start = { date: outlook.start?.date, timeZone: 'UTC' };
    event.end = { date: outlook.end?.date, timeZone: 'UTC' };
  } else {
    event.start = {
      dateTime: outlook.start?.dateTime,
      timeZone: outlook.start?.timeZone || 'UTC',
    };
    event.end = {
      dateTime: outlook.end?.dateTime,
      timeZone: outlook.end?.timeZone || 'UTC',
    };
  }

  return event;
}

/**
 * Google イベントから Outlook イベント作成用のペイロードを生成する
 * @param {Object} google - Google Calendar イベントオブジェクト
 * @returns {Object} Outlook イベント作成/更新用のペイロード
 */
function buildOutlookEvent(google) {
  const isAllDay = !!google.start?.date;
  const event = {
    subject: google.summary || '(no title)',
    body: {
      contentType: 'text',
      content: google.description || '',
    },
    location: { displayName: google.location || '' },
    isAllDay,
  };

  if (isAllDay) {
    event.start = { date: google.start?.date };
    event.end = { date: google.end?.date };
  } else {
    event.start = {
      dateTime: google.start?.dateTime,
      timeZone: google.start?.timeZone || 'UTC',
    };
    event.end = {
      dateTime: google.end?.dateTime,
      timeZone: google.end?.timeZone || 'UTC',
    };
  }

  return event;
}

module.exports = {
  normalizeOutlookEvent,
  normalizeGoogleEvent,
  eventHash,
  buildGoogleEvent,
  buildOutlookEvent,
};
