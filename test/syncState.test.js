/**
 * syncState（SQLite データベース）モジュールの単体テスト
 */

const assert = require('node:assert/strict');
const { describe, it, before } = require('node:test');

// テスト用にインメモリ DB を使用
process.env.DB_PATH = ':memory:';
const db = require('../src/database/syncState');

describe('syncState', () => {
  before(async () => {
    await db.initDatabase();
  });

  it('マッピングを作成して Outlook ID で検索できる', async () => {
    const id = await db.createMapping({
      outlookId: 'outlook-1',
      googleId: 'google-1',
      googleCalendarId: 'primary',
      outlookUpdated: '2026-06-27T10:00:00Z',
      googleUpdated: '2026-06-27T10:00:00Z',
    });
    assert.ok(id > 0);

    const found = await db.findByOutlookId('outlook-1');
    assert.equal(found.google_id, 'google-1');
    assert.equal(found.google_calendar_id, 'primary');
  });

  it('Google ID でマッピングを検索できる', async () => {
    const found = await db.findByGoogleId('google-1');
    assert.equal(found.outlook_id, 'outlook-1');
  });

  it('マッピングを更新できる', async () => {
    const mapping = await db.findByOutlookId('outlook-1');
    await db.updateMapping(mapping.id, {
      outlookUpdated: '2026-06-27T12:00:00Z',
      googleUpdated: '2026-06-27T12:00:00Z',
    });
    const updated = await db.findByOutlookId('outlook-1');
    assert.equal(updated.outlook_updated, '2026-06-27T12:00:00Z');
  });

  it('全マッピングを取得できる', async () => {
    const mappings = await db.getAllMappings();
    assert.equal(mappings.length, 1);
  });

  it('同期実行履歴を作成・完了できる', async () => {
    const runId = await db.createSyncRun(new Date(), 'running');
    assert.ok(runId > 0);
    await db.finishSyncRun(runId, 'success', '{"created":1}');
    const latest = await db.getLatestSyncRun();
    assert.equal(latest.status, 'success');
    assert.equal(latest.details, '{"created":1}');
  });

  it('マッピングを削除できる', async () => {
    const mapping = await db.findByOutlookId('outlook-1');
    await db.deleteMapping(mapping.id);
    const found = await db.findByOutlookId('outlook-1');
    assert.equal(found, undefined);
  });
});
