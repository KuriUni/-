# 出勤簿入力 同期サービス（Google Cloud Run版）

Apps Script版（`../Code.gs`）と同じAPI（ping / sync / list / markReflected）を
Cloud Run で動かす版です。入力ページの接続先URLを差し替えるだけで移行できます。
本番の出勤簿（xlsx）には触れません。

## デプロイ手順（Google Cloud）

前提: GCPプロジェクトと課金アカウント（Cloud Runは無料枠内ならほぼ0円）。

```bash
# 1. API有効化
gcloud services enable run.googleapis.com sheets.googleapis.com \
  cloudbuild.googleapis.com secretmanager.googleapis.com

# 2. 合言葉をSecret Managerへ（実値はリポジトリに入れない）
printf '%s' 'ここに合言葉' | gcloud secrets create attendance-token --data-file=-

# 3. デプロイ（未認証アクセス許可。合言葉で保護する）
gcloud run deploy attendance-sync \
  --source . --region asia-northeast1 --allow-unauthenticated \
  --set-env-vars SPREADSHEET_ID=ここに入力用スプレッドシートのID \
  --set-secrets TOKEN=attendance-token:latest
```

4. デプロイで表示されるサービスアカウント（`...-compute@developer.gserviceaccount.com`）
   に、「出勤簿入力用」スプレッドシートを編集者として共有する
5. 発行されたURL（`https://attendance-sync-....run.app`）を入力ページ側に登録する

## 注意

- シート直接編集時の onEdit フラグ付けは Apps Script 版だけの機能です。
  Cloud Run版では、直接編集した行の更新時刻・反映待ちは付きません。
- 同期は全行を読み直して書き戻す方式です（件数が少ない前提）。
