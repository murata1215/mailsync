# Changelog

## 2026-06-27

### 概要

Outlook (Microsoft 365) と Google カレンダーを双方向同期する PM2 常駐サーバーの骨格を実装した。

### 詳細

- `rules/devrelay.md`、CLAUDE.md に DevRelay Agreement v6 を適用
- Node.js + Express + Microsoft Graph API + Google Calendar API + SQLite + node-cron による同期サーバーを構築
- 認証フロー
  - Microsoft OAuth2 認可コードフロー（ConfidentialClientApplication + リフレッシュトークン永続化）
  - Google OAuth2 認可コードフロー（offline + リフレッシュトークン永続化）
- 同期ロジック
  - 過去 30 日〜未来 365 日のイベントを取得
  - 既存マッピングと内容ハッシュでイベントを紐付け
  - 未紐付けイベントを相手側に新規作成
  - 両方に変更があった場合は「最終更新時刻が新しい方」を優先（last-modified-wins）
- サーバー機能
  - 1 時間ごとの定期同期（`CRON_SCHEDULE` 可変）
  - 手動同期 API (`POST /sync`)
  - 認証・ステータス確認用の簡易 Web 画面
- テスト
  - `test/eventMapper.test.js` でイベント変換・ハッシュを検証
  - `test/syncState.test.js` で SQLite マッピング/履歴を検証
- 設定ファイル
  - `.env.example`、`.gitignore`、`ecosystem.config.yml`（PM2）を追加

