/**
 * eventMapper モジュールの単体テスト
 */

const assert = require('node:assert/strict');
const { describe, it } = require('node:test');
const mapper = require('../src/sync/eventMapper');

describe('eventMapper', () => {
  it('Outlook の通常イベントを正規化できる', () => {
    const event = {
      subject: 'Meeting',
      start: { dateTime: '2026-06-27T10:00:00.0000000' },
      end: { dateTime: '2026-06-27T11:00:00.0000000' },
      isAllDay: false,
      location: { displayName: 'Room A' },
    };
    const normalized = mapper.normalizeOutlookEvent(event);
    assert.equal(normalized.subject, 'meeting');
    assert.equal(normalized.start, '2026-06-27T10:00:00.0000000');
    assert.equal(normalized.isAllDay, false);
    assert.equal(normalized.location, 'room a');
  });

  it('Outlook の終日イベントを正規化できる', () => {
    const event = {
      subject: 'Holiday',
      start: { date: '2026-06-27' },
      end: { date: '2026-06-28' },
      isAllDay: true,
    };
    const normalized = mapper.normalizeOutlookEvent(event);
    assert.equal(normalized.isAllDay, true);
    assert.equal(normalized.start, '2026-06-27');
    assert.equal(normalized.end, '2026-06-28');
  });

  it('Google の終日イベントを正規化できる', () => {
    const event = {
      summary: 'Holiday',
      start: { date: '2026-06-27' },
      end: { date: '2026-06-28' },
    };
    const normalized = mapper.normalizeGoogleEvent(event);
    assert.equal(normalized.isAllDay, true);
    assert.equal(normalized.subject, 'holiday');
  });

  it('同じ内容のイベントは同じハッシュになる', () => {
    const o = {
      subject: 'Sync Test',
      start: { dateTime: '2026-06-27T10:00:00.0000000' },
      end: { dateTime: '2026-06-27T11:00:00.0000000' },
      isAllDay: false,
      location: { displayName: 'Office' },
    };
    const g = {
      summary: 'Sync Test',
      start: { dateTime: '2026-06-27T10:00:00.0000000' },
      end: { dateTime: '2026-06-27T11:00:00.0000000' },
      location: 'Office',
    };
    const h1 = mapper.eventHash(mapper.normalizeOutlookEvent(o));
    const h2 = mapper.eventHash(mapper.normalizeGoogleEvent(g));
    assert.equal(h1, h2);
  });

  it('Outlook イベントから Google イベントを生成できる', () => {
    const outlook = {
      subject: 'Team Meeting',
      bodyPreview: 'Discuss agenda',
      start: { dateTime: '2026-06-27T10:00:00.0000000', timeZone: 'Asia/Tokyo' },
      end: { dateTime: '2026-06-27T11:00:00.0000000', timeZone: 'Asia/Tokyo' },
      isAllDay: false,
      location: { displayName: 'Room A' },
    };
    const google = mapper.buildGoogleEvent(outlook);
    assert.equal(google.summary, 'Team Meeting');
    assert.equal(google.description, 'Discuss agenda');
    assert.equal(google.start.dateTime, '2026-06-27T10:00:00.0000000');
    assert.equal(google.start.timeZone, 'Asia/Tokyo');
    assert.equal(google.location, 'Room A');
  });

  it('Google 終日イベントから Outlook 終日イベントを生成できる', () => {
    const google = {
      summary: 'Vacation',
      description: 'Time off',
      start: { date: '2026-06-27' },
      end: { date: '2026-06-28' },
      location: 'Home',
    };
    const outlook = mapper.buildOutlookEvent(google);
    assert.equal(outlook.subject, 'Vacation');
    assert.equal(outlook.isAllDay, true);
    assert.equal(outlook.start.date, '2026-06-27');
    assert.equal(outlook.end.date, '2026-06-28');
    assert.equal(outlook.location.displayName, 'Home');
  });
});
