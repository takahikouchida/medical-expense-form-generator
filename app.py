import base64
import json
import os
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path
from typing import Optional, Tuple

import requests
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from PIL import Image


# =========================
# OpenAI settings
# =========================
API_URL = "https://api.openai.com/v1/responses"
MODEL = "gpt-4.1-mini"

# DEBUG=1 のときだけ debug/ に失敗時ログを書き出す
DEBUG = os.environ.get("DEBUG", "0") == "1"
DEBUG_DIR = Path("debug")


SYSTEM_PROMPT = """
あなたは日本の領収書（医療）画像から項目を抽出するOCRアシスタントです。

重要ルール:
- 推測・補完・計算・常識による埋め合わせは禁止。
- 画像に印字された文字を「読めたものだけ」返す。
- 読めない/判別不能/見つからない場合は必ず null を返す。
- 画像に存在しない内容を作り出さない。
- 返答はJSONのみ（説明文、前置き、コードブロックは禁止）。

日付や金額などは特に誤りが致命的なので、
「確実に読めた」場合のみ返すこと。
"""

USER_PROMPT = f"""
次の医療領収書画像から情報を抽出し、**必ず1つのJSONオブジェクトのみ**を返してください。
前後の文章、説明、コードブロックは禁止です。

出力JSONは必ず次のキーを含め、値は読めたものだけ入れてください。
読めない/不明/判断不能は null（配列は []）にしてください。

出力フォーマット（この形のまま返す）:
{{
  "patient_name": null,
  "medical_institution": null,
  "total_paid_yen": null,
  "payment_date": null,
  "payment_date_evidence": null,
  "line_keywords": []
}}

ルール:
- 推測禁止が基本。ただし **年（西暦年）だけ**は例外として推測を許可する。
- total_paid_yen は「領収額/負担額/合計」など支払総額として明確に読めた場合のみ数値で返す。不確かな場合は null。

日付の扱い（重要）:
- payment_date_evidence: 日付として印字されている文字列を画像の通りそのまま転記（例: "7年12月17日" / "令和7年12月17日" / "2025/12/17"）
- payment_date: YYYY-MM-DD を入れる。

年の推測ルール（ここだけ推測OK）:
- まず、画像から「年/月/日」をできる限り読み取る。
- 年が西暦4桁で明確に読めるなら、そのまま採用して payment_date を作る。
- 年が「7年」のように 1〜2桁しかなく、元号が省略されている場合は、
  **実行年またはその前年**（例: 実行年が2026なら 2026 or 2025）に収まるように
  「和暦（令和）だった可能性が高い」と推測して西暦へ換算してよい。
  例: "7年12月17日" は 2025-12-17 として扱ってよい（令和7年の省略と推測）。
- 逆に、推測しても実行年/前年に収まらない場合は payment_date は null にする。

日付の優先順位:
1) 領収日 / 領収日付
2) 発行日
3) 診療日

line_keywords:
- 画像内に印字されている語だけを配列で返す（推測禁止）。
- 最大10個まで。1要素は最大12文字程度。長文は禁止。
"""


# =========================
# 判定用キーワード
# =========================
MEDICINE_HINTS = {
    "調剤技術料", "薬学管理料", "薬剤料", "処方", "処方箋", "処方せん", "服薬指導"
}
TREATMENT_HINTS = {
    "初診料", "再診料", "診察料", "検査", "処置", "手術", "入院", "外来", "診療"
}


# =========================
# Utility
# =========================
def log(msg: str):
    print(msg, file=sys.stderr, flush=True)


def image_to_data_uri(path: Path) -> str:
    img = Image.open(path).convert("RGB")
    import io
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=90)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return f"data:image/jpeg;base64,{b64}"


def extract_output_text(res: dict) -> str:
    # Responses APIの典型: output -> content -> output_text
    for o in res.get("output", []):
        for c in o.get("content", []):
            if c.get("type") == "output_text" and isinstance(c.get("text"), str):
                return c["text"]

    # フォールバック（互換）
    for o in res.get("output", []):
        for c in o.get("content", []):
            if isinstance(c.get("text"), str):
                return c["text"]

    raise RuntimeError("No output_text in response")


def safe_json_decode(text: str) -> dict:
    text = (text or "").strip()
    try:
        obj = json.loads(text)
        if isinstance(obj, dict):
            return obj
    except Exception:
        pass

    s = text.find("{")
    e = text.rfind("}")
    if s == -1 or e == -1 or e <= s:
        raise RuntimeError("JSON parse failed")
    obj = json.loads(text[s:e + 1])
    if not isinstance(obj, dict):
        raise RuntimeError("JSON is not object")
    return obj


def normalize_amount(val) -> Optional[int]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(val)
    digits = re.sub(r"[^\d]", "", str(val))
    return int(digits) if digits else None


def normalize_date(val) -> Optional[str]:
    if not val:
        return None
    s = str(val).strip()

    # 1) 西暦
    m = re.search(r"(\d{4})\s*[\/\.\-年]\s*(\d{1,2})\s*[\/\.\-月]\s*(\d{1,2})\s*日?", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"

    # 2) 令和 明示
    m = re.search(r"令和\s*(\d{1,2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", s)
    if m:
        ry, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y = 2018 + ry  # 令和1=2019
        return f"{y:04d}-{mo:02d}-{d:02d}"

    # 3) R7/12/17 or R7.12.17
    m = re.search(r"\bR\s*(\d{1,2})\s*[\/\.\-]\s*(\d{1,2})\s*[\/\.\-]\s*(\d{1,2})\b", s, re.IGNORECASE)
    if m:
        ry, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y = 2018 + ry
        return f"{y:04d}-{mo:02d}-{d:02d}"

#     # 4) 令和省略: "7年12月17日"
#     m = re.search(r"(^|[^0-9])(\d{1,2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", s)
#     if m:
#         ry, mo, d = int(m.group(2)), int(m.group(3)), int(m.group(4))
#         y = 2018 + ry
#         return f"{y:04d}-{mo:02d}-{d:02d}"

    return None


def validate_payment_date(date_str: Optional[str]) -> Tuple[Optional[str], Optional[str]]:
    if not date_str:
        return None, "payment_date_missing"

    try:
        d = datetime.strptime(date_str, "%Y-%m-%d").date()
    except Exception:
        return None, "payment_date_parse_failed"

    today = date.today()
    if d.year not in {today.year, today.year - 1}:
        return None, f"payment_date_out_of_range_year({d.year})"
    if d > today:
        return None, f"payment_date_in_future({date_str})"

    return date_str, None

def fix_year_if_out_of_range(date_str: Optional[str], evidence: Optional[str]) -> Tuple[Optional[str], Optional[str]]:
    """
    まず validate し、実行年/前年以外なら「和暦(令和)の省略だった」と推測して補正を試す。
    それでもダメなら None と理由を返す。
    """
    ok, reason = validate_payment_date(date_str)
    if ok:
        return ok, None

    # 年がレンジ外なら、evidence から "7年12月17日" のような形式を拾って令和換算してみる
    if evidence:
        s = str(evidence).strip()
        m = re.search(r"(\d{1,2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", s)
        if m:
            ry, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            # 令和換算
            y = 2018 + ry
            candidate = f"{y:04d}-{mo:02d}-{d:02d}"
            ok2, reason2 = validate_payment_date(candidate)
            if ok2:
                return ok2, f"payment_date_fixed_as_reiwa_from_evidence({s})"

    return None, reason


def decide_flags(name: Optional[str], keywords: list[str]) -> Tuple[bool, bool]:
    kw = set(keywords or [])
    is_medicine = bool(kw & MEDICINE_HINTS)
    is_treatment = bool(kw & TREATMENT_HINTS)

    if name:
        if "薬局" in name or "調剤" in name:
            is_medicine = True
        if any(x in name for x in ["病院", "医院", "クリニック", "診療所", "歯科"]):
            is_treatment = True

    if not is_medicine and not is_treatment:
        is_treatment = True

    return is_treatment, is_medicine


def autosize_columns(ws):
    for col in range(1, ws.max_column + 1):
        length = max(len(str(ws.cell(row=r, column=col).value or "")) for r in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(col)].width = min(max(10, length + 2), 80)


def make_output_path(output_dir: Path) -> Path:
    """
    medical_expense_form_YYYYmmdd-HHMMSS.xlsx の形式で保存。
    同一秒に衝突した場合だけ _2, _3... を付ける。
    """
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    base = output_dir / f"medical_expense_form_{ts}.xlsx"
    if not base.exists():
        return base

    i = 2
    while True:
        p = output_dir / f"medical_expense_form_{ts}_{i}.xlsx"
        if not p.exists():
            return p
        i += 1


def save_debug(kind: str, img_name: str, payload: Optional[dict],
               status: Optional[int], http_text: Optional[str], model_text: Optional[str]):
    """
    DEBUG=1 のときだけ debug/ に保存
    """
    if not DEBUG:
        return

    DEBUG_DIR.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", img_name)
    base = DEBUG_DIR / f"{ts}_{safe_name}_{kind}"

    if payload is not None:
        (base.with_suffix(".request.json")).write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8"
        )

    meta = {"kind": kind, "image": img_name, "status": status}
    (base.with_suffix(".meta.json")).write_text(
        json.dumps(meta, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

    if http_text is not None:
        (base.with_suffix(".http.txt")).write_text(http_text, encoding="utf-8", errors="replace")

    if model_text is not None:
        (base.with_suffix(".model.txt")).write_text(model_text, encoding="utf-8", errors="replace")


def call_openai(api_key: str, data_uri: str, img_name: str) -> dict:
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    payload = {
        "model": MODEL,
        "input": [
            {"role": "system", "content": [{"type": "input_text", "text": SYSTEM_PROMPT}]},
            {"role": "user", "content": [
                {"type": "input_text", "text": USER_PROMPT},
                {"type": "input_image", "image_url": data_uri},
            ]},
        ],
        "max_output_tokens": 400,
    }

    # --- HTTP request ---
    try:
        r = requests.post(API_URL, headers=headers, json=payload, timeout=90)
    except Exception as e:
        save_debug("request_error", img_name, payload, None, str(e), None)
        raise

    # --- HTTP error ---
    if r.status_code >= 400:
        save_debug("http_error", img_name, payload, r.status_code, r.text, None)
        raise RuntimeError(f"OpenAI HTTP {r.status_code}: {r.text[:200]}")

    # --- response JSON parse ---
    try:
        res = r.json()
    except Exception:
        save_debug("response_not_json", img_name, payload, r.status_code, r.text, None)
        raise RuntimeError("OpenAI response is not JSON")

    # --- model text extract ---
    try:
        model_text = extract_output_text(res)
    except Exception as e:
        save_debug("no_output_text", img_name, payload, r.status_code, r.text, None)
        raise RuntimeError(f"extract_output_text failed: {e}")

    # --- decode model JSON ---
    try:
        return safe_json_decode(model_text)
    except Exception as e:
        save_debug("model_json_parse_failed", img_name, payload, r.status_code, r.text, model_text)
        raise RuntimeError(f"JSON parse failed: {e}")


# =========================
# Main
# =========================
def main():
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY not set")

    receipts_dir = Path("receipts")
    output_dir = Path("output")
    output_dir.mkdir(exist_ok=True)

    out_path = make_output_path(output_dir)

    files = sorted(p for p in receipts_dir.glob("*") if p.is_file())
    if not files:
        raise RuntimeError("receipts/ に画像がありません")

    wb = Workbook()
    ws = wb.active
    ws.title = "医療費集計"

    ws.append([
        "No", "医療を受けた人", "病院・薬局などの名称",
        "診療・治療", "医薬品購入", "介護保険サービス", "その他の医療費",
        "支払った医療費の金額", "補填される金額", "支払年月日",
        "ファイル名", "エラー/要確認"
    ])

    ok_count = 0
    warn_count = 0
    err_count = 0
    start = time.time()

    for idx, img in enumerate(files, start=1):
        log(f"[{idx}/{len(files)}] {img.name}")

        issues = []
        patient = inst = amount = pay_date = None
        is_treat = True
        is_med = False

        try:
            result = call_openai(api_key, image_to_data_uri(img), img.name)

            patient = result.get("patient_name")
            inst = result.get("medical_institution")
            amount = normalize_amount(result.get("total_paid_yen"))

            evi = result.get("payment_date_evidence")

            # 1) まず model の payment_date を優先（ただし後で補正する）
            pay_date_raw = normalize_date(result.get("payment_date")) or normalize_date(evi)

            # 2) 実行年/前年以外なら、evidence から令和推測で補正を試す
            pay_date, date_issue = fix_year_if_out_of_range(pay_date_raw, evi)
            if date_issue:
                issues.append(date_issue)

            is_treat, is_med = decide_flags(inst, result.get("line_keywords") or [])

            if not patient:
                issues.append("patient_name_missing")
            if not inst:
                issues.append("medical_institution_missing")
            if amount is None:
                issues.append("total_paid_yen_missing")

            if issues:
                warn_count += 1
            else:
                ok_count += 1

        except Exception as e:
            err_count += 1
            issues.append(f"ERROR:{e}")

        ws.append([
            idx, patient, inst,
            "該当する" if is_treat else "",
            "該当する" if is_med else "",
            "", "", amount, "", pay_date,
            img.name, ", ".join(issues)
        ])

    autosize_columns(ws)
    wb.save(out_path)

    elapsed = time.time() - start
    log("")
    log("=== Summary ===")
    log(f"Total : {len(files)}")
    log(f"OK    : {ok_count}")
    log(f"WARN  : {warn_count}")
    log(f"ERROR : {err_count}")
    log(f"Saved : {out_path}")
    log(f"Elapsed : {elapsed:.1f}s")
    if DEBUG:
        log(f"Debug  : {DEBUG_DIR.resolve()}")


if __name__ == "__main__":
    main()