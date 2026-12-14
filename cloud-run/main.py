"""出勤簿入力 同期サービス（Google Cloud Run版）

Apps Script版（../Code.gs）と同じAPIを、Cloud Run上のHTTPサービスとして提供する。
入力ページ → このサービス → 「出勤簿入力用」スプレッドシート（Sheets API）
本番の出勤簿（xlsx）には触れない。

環境変数:
  TOKEN            ページ側と共有する合言葉（Secret Manager推奨）
  SPREADSHEET_ID   「出勤簿入力用」スプレッドシートのID
認証: Cloud Runのサービスアカウントに、対象スプレッドシートの編集権限を共有しておく。
"""
import os
import re
from datetime import datetime, timezone, timedelta

from flask import Flask, jsonify, request
from googleapiclient.discovery import build
import google.auth

TOKEN = os.environ["TOKEN"]
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
SHEET_NAME = "入力"
HEADERS = ["日付", "勤怠区分", "作業開始時刻", "作業終了時刻", "休憩時間",
           "勤務場所", "経費", "定期券期間内", "備考"]
EXTRA_HEADERS = ["更新時刻", "反映待ち", "チェック"]
JST = timezone(timedelta(hours=9))

app = Flask(__name__)
_sheets = None


def sheets():
    global _sheets
    if _sheets is None:
        creds, _ = google.auth.default(
            scopes=["https://www.googleapis.com/auth/spreadsheets"])
        _sheets = build("sheets", "v4", credentials=creds).spreadsheets()
    return _sheets


def get_values(rng):
    return sheets().values().get(
        spreadsheetId=SPREADSHEET_ID, range=rng).execute().get("values", [])


def set_values(rng, values):
    sheets().values().update(
        spreadsheetId=SPREADSHEET_ID, range=rng,
        valueInputOption="USER_ENTERED", body={"values": values}).execute()


def ensure_sheet():
    meta = sheets().get(spreadsheetId=SPREADSHEET_ID).execute()
    names = [s["properties"]["title"] for s in meta["sheets"]]
    if SHEET_NAME not in names:
        sheets().batchUpdate(spreadsheetId=SPREADSHEET_ID, body={"requests": [
            {"addSheet": {"properties": {"title": SHEET_NAME}}}]}).execute()
    head = (get_values(f"{SHEET_NAME}!A1:L1") or [[]])[0]
    head += [""] * (12 - len(head))
    for i, h in enumerate(HEADERS):
        if head[i] != h:
            if head[i]:
                raise ValueError(f"見出しが想定と違います（{i + 1}列目）。")
            set_values(f"{SHEET_NAME}!{chr(65 + i)}1", [[h]])
    set_values(f"{SHEET_NAME}!J1:L1", [EXTRA_HEADERS])


def norm_date(v):
    m = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(v or "").strip())
    if not m:
        return ""
    return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"


def norm_time(v):
    m = re.match(r"^(\d{1,2}):(\d{2})", str(v or "").strip())
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else ""


def check_row(start, end):
    if bool(start) != bool(end):
        return "開始・終了時刻は両方入力"
    if start and start == end:
        return "開始と終了が同じ時刻"
    return ""


def date_row_map():
    rows = get_values(f"{SHEET_NAME}!A2:A")
    return {norm_date(r[0]): i + 2 for i, r in enumerate(rows)
            if r and norm_date(r[0])}


def do_sync(upserts, deletes):
    rows = get_values(f"{SHEET_NAME}!A2:L")
    by_date = {}
    for r in rows:
        r = r + [""] * (12 - len(r))
        d = norm_date(r[0])
        if d:
            by_date[d] = r
    for d in deletes:
        by_date.pop(d, None)
    now = datetime.now(JST).strftime("%Y-%m-%d %H:%M:%S")
    for en in upserts:
        by_date[en["date"]] = [
            en["date"], en.get("category", ""), en.get("startTime", ""),
            en.get("endTime", ""), en.get("breakTime", ""),
            en.get("workplace", ""),
            "" if en.get("expense") is None else en["expense"],
            bool(en.get("commuterPass")), en.get("note", ""),
            now, True,
            check_row(norm_time(en.get("startTime")), norm_time(en.get("endTime"))),
        ]
    out = [by_date[d] for d in sorted(by_date)]
    sheets().values().clear(
        spreadsheetId=SPREADSHEET_ID, range=f"{SHEET_NAME}!A2:L").execute()
    if out:
        set_values(f"{SHEET_NAME}!A2:L{1 + len(out)}", out)


def do_list():
    rows = get_values(f"{SHEET_NAME}!A2:I")
    result = []
    for i, r in enumerate(rows):
        r = r + [""] * (9 - len(r))
        if all(c == "" for c in r):
            continue
        date = norm_date(r[0])
        if not date:
            raise ValueError(f"{i + 2}行目の日付を読み取れません。")
        expense = None
        if str(r[6]).strip() != "":
            expense = float(re.sub(r"[¥,]", "", str(r[6])))
            expense = int(expense) if expense == int(expense) else expense
        result.append({
            "date": date, "category": str(r[1]),
            "startTime": norm_time(r[2]), "endTime": norm_time(r[3]),
            "breakTime": norm_time(r[4]), "workplace": str(r[5]),
            "expense": expense,
            "commuterPass": str(r[7]).upper() == "TRUE" or r[7] is True,
            "note": str(r[8]),
        })
    return result


def do_mark_reflected(dates):
    m = date_row_map()
    for d in dates:
        if d in m:
            set_values(f"{SHEET_NAME}!K{m[d]}", [[False]])


@app.route("/", methods=["POST"])
def handle():
    body = request.get_json(force=True, silent=True) or {}
    if body.get("token") != TOKEN:
        return jsonify(ok=False, error="合言葉が一致しません。")
    try:
        ensure_sheet()
        action = body.get("action")
        if action == "ping":
            return jsonify(ok=True)
        if action == "sync":
            do_sync(body.get("upserts", []), body.get("deletes", []))
            return jsonify(ok=True)
        if action == "list":
            return jsonify(ok=True, rows=do_list())
        if action == "markReflected":
            do_mark_reflected(body.get("dates", []))
            return jsonify(ok=True)
        return jsonify(ok=False, error="不明な操作です。")
    except Exception as e:  # noqa: BLE001
        return jsonify(ok=False, error=f"Cloud Runでエラー: {e}")


@app.route("/healthz")
def healthz():
    return "ok"


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8080")))
