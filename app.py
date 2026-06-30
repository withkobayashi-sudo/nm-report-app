from __future__ import annotations

import base64
import gc
import io
import re
import unicodedata
import zipfile
from copy import copy
from datetime import date
from pathlib import Path
from typing import Any, Iterable, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell


EXPECTED_ATTRIBUTES = {"役員", "準役員", "会員", "幹事候補", "見学"}
MAX_UPLOAD_BYTES = 10 * 1024 * 1024
MAX_UNCOMPRESSED_EXCEL_BYTES = 100 * 1024 * 1024
PRICE_BY_CATEGORY = {
    "自支部役員": 0,
    "役員": 1_000,
    "準役員": 1_000,
    "幹事候補": 3_000,
    "会員": 3_000,
    "ゲスト": 3_000,
    "見学": 1_000,
}

# Used only when a full Japanese name has no separating space. A match must be
# found at the beginning of the name; otherwise the app leaves the value intact
# and asks the user to verify it instead of making a risky split.
COMMON_JAPANESE_SURNAMES = {
    "佐々木", "長谷川", "五十嵐", "久保田", "大久保", "小野寺", "小笠原", "宇佐美",
    "佐藤", "鈴木", "高橋", "田中", "伊藤", "渡辺", "山本", "中村", "小林", "加藤",
    "吉田", "山田", "佐々木", "山口", "松本", "井上", "木村", "林", "斎藤", "清水",
    "山崎", "森", "池田", "橋本", "阿部", "石川", "山下", "中島", "石井", "小川",
    "前田", "岡田", "長谷川", "藤田", "後藤", "近藤", "村上", "遠藤", "青木", "坂本",
    "斉藤", "福田", "太田", "西村", "藤井", "金子", "岡本", "藤原", "三浦", "中野",
    "中川", "原田", "松田", "竹内", "小野", "田村", "中山", "和田", "石田", "森田",
    "上田", "原", "内田", "柴田", "酒井", "宮崎", "横山", "高木", "安藤", "宮本",
    "大野", "小島", "谷口", "今井", "工藤", "高田", "増田", "丸山", "杉山", "村田",
    "大塚", "新井", "小山", "平野", "藤本", "河野", "上野", "武田", "野口", "松井",
    "千葉", "岩崎", "菅原", "木下", "久保", "野村", "松尾", "佐野", "市川", "杉本",
    "古川", "大西", "島田", "浜田", "菊地", "北村", "水野", "桜井", "吉川", "山内",
    "西田", "西川", "飯田", "本田", "沢田", "辻", "関", "田口", "飯塚", "川口",
}


def normalize_text(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip()


def compact_text(value: Any) -> str:
    text = normalize_text(value).lower()
    return re.sub(r"[\s\u3000()（）\[\]【】・:：/_-]", "", text)


def canonical_id(value: Any) -> str:
    text = normalize_text(value)
    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".", 1)[0]
    return text


def split_person_name(value: Any) -> tuple[str, str, str]:
    """Return (last name, first name, method) where method is space/inferred/unsplit."""
    text = normalize_text(value)
    if not text:
        return "", "", "unsplit"
    parts = re.split(r"[\s\u3000]+", text, maxsplit=1)
    if len(parts) == 2 and parts[0] and parts[1]:
        return parts[0], parts[1], "space"

    compact_name = re.sub(r"[\s\u3000]+", "", text)
    matches = [
        surname
        for surname in COMMON_JAPANESE_SURNAMES
        if compact_name.startswith(surname) and len(compact_name) > len(surname)
    ]
    if matches:
        surname = max(matches, key=len)
        return surname, compact_name[len(surname):], "inferred"
    return compact_name, "", "unsplit"


def is_guest_id(value: Any) -> bool:
    return compact_text(value) in {"", "ゲスト", "なし", "無し", "none", "nan"}


COLUMN_ALIASES = {
    "timestamp": ["タイムスタンプ", "回答日時", "送信日時", "timestamp"],
    "name": ["名前", "氏名", "お名前"],
    "last_name": ["姓", "名字", "苗字"],
    "first_name": ["名"],
    "email": ["メールアドレス", "email", "e-mail", "mail"],
    "member_id": ["nm会員id", "nm会員ｉｄ", "ニーズマッチid", "ニーズマッチｉｄ"],
    "attribute": ["属性", "会員属性", "役職"],
    "branch": ["所属支部", "支部名", "所属"],
    "event_date": ["参加日", "開催日", "参加日時", "例会日"],
    "phone": ["電話番号", "携帯番号", "tel", "電話"],
}


def detect_columns(columns: Iterable[Any]) -> dict[str, str]:
    originals = [str(c) for c in columns]
    compacted = {c: compact_text(c) for c in originals}
    result: dict[str, str] = {}
    for key, aliases in COLUMN_ALIASES.items():
        alias_values = [compact_text(a) for a in aliases]
        # Exact matches first. This prevents 「名」 from matching 「名前」.
        match = next((c for c in originals if compacted[c] in alias_values), None)
        if match is None:
            match = next(
                (c for c in originals if any(a and a in compacted[c] for a in alias_values)),
                None,
            )
        if match is not None:
            result[key] = match
    return result


def validate_uploaded_content(raw: bytes, filename: str) -> str:
    suffix = Path(filename).suffix.lower()
    if suffix not in {".csv", ".xlsx", ".xlsm"}:
        raise ValueError("対応していないファイル形式です。")
    if not raw:
        raise ValueError("ファイルが空です。")
    if len(raw) > MAX_UPLOAD_BYTES:
        raise ValueError("ファイルサイズが10MBを超えています。")
    if suffix == ".csv":
        if b"\x00" in raw:
            raise ValueError("CSVとして読み取れないデータです。")
        return suffix

    if not zipfile.is_zipfile(io.BytesIO(raw)):
        raise ValueError("正しいExcelファイルではありません。")
    with zipfile.ZipFile(io.BytesIO(raw)) as archive:
        names = set(archive.namelist())
        if "[Content_Types].xml" not in names or "xl/workbook.xml" not in names:
            raise ValueError("正しいExcelブックではありません。")
        uncompressed_size = sum(info.file_size for info in archive.infolist())
        if uncompressed_size > MAX_UNCOMPRESSED_EXCEL_BYTES:
            raise ValueError("展開後のファイルサイズが大きすぎます。")
    return suffix


def read_survey(uploaded_file: Any, filename: Optional[str] = None) -> pd.DataFrame:
    name = filename or getattr(uploaded_file, "name", "")
    raw = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    suffix = validate_uploaded_content(raw, name)
    if suffix == ".csv":
        last_error: Optional[Exception] = None
        for encoding in ("utf-8-sig", "cp932", "shift_jis"):
            try:
                return pd.read_csv(io.BytesIO(raw), encoding=encoding)
            except UnicodeDecodeError as exc:
                last_error = exc
        raise ValueError("CSVの文字コードを判定できませんでした。UTF-8またはShift-JISで保存してください。") from last_error
    if suffix in {".xlsx", ".xlsm"}:
        return pd.read_excel(io.BytesIO(raw), dtype=object)
    raise ValueError("アンケートはCSV、XLSX、XLSMのいずれかを選択してください。")


def _value_series(df: pd.DataFrame, column_map: dict[str, str], key: str) -> pd.Series:
    if key not in column_map:
        return pd.Series([""] * len(df), index=df.index, dtype=object)
    return df[column_map[key]].map(normalize_text)


def prepare_participants(df: pd.DataFrame, event_date: date) -> tuple[pd.DataFrame, list[str]]:
    warnings: list[str] = []
    columns = detect_columns(df.columns)
    missing = []
    if "event_date" not in columns:
        missing.append("参加日")
    if "member_id" not in columns:
        missing.append("NM会員ID（またはニーズマッチID）")
    if not ({"last_name", "first_name"} <= columns.keys()) and "name" not in columns:
        missing.append("名前、または姓・名")
    if missing:
        raise ValueError("必須列が見つかりません: " + "、".join(missing))

    work = df.copy()
    event_dates = pd.to_datetime(work[columns["event_date"]], errors="coerce").dt.date
    invalid_dates = int(event_dates.isna().sum())
    if invalid_dates:
        warnings.append(f"参加日を日付として読み取れない回答が{invalid_dates}件あり、対象外にしました。")
    work = work.loc[event_dates == event_date].copy()
    if work.empty:
        return pd.DataFrame(columns=["member_id", "last_name", "first_name", "email", "phone", "attribute", "branch", "kind"]), warnings

    work["member_id"] = _value_series(work, columns, "member_id").map(canonical_id)
    work["email"] = _value_series(work, columns, "email")
    work["phone"] = _value_series(work, columns, "phone")
    work["attribute"] = _value_series(work, columns, "attribute").map(lambda x: re.sub(r"\s+", "", x))
    work["branch"] = _value_series(work, columns, "branch")

    if "last_name" in columns and "first_name" in columns:
        work["last_name"] = _value_series(work, columns, "last_name")
        work["first_name"] = _value_series(work, columns, "first_name")
    else:
        names = _value_series(work, columns, "name")
        split_values: list[tuple[str, str]] = []
        unsplit_names: list[str] = []
        inferred_names: list[str] = []
        for raw_name in names:
            last_name, first_name, method = split_person_name(raw_name)
            split_values.append((last_name, first_name))
            if method == "inferred":
                inferred_names.append(f"{last_name} / {first_name}")
            elif method == "unsplit" and last_name:
                unsplit_names.append(last_name)
        work["last_name"] = [v[0] for v in split_values]
        work["first_name"] = [v[1] for v in split_values]
        if inferred_names:
            sample = "、".join(inferred_names[:5])
            warnings.append(f"スペースのない姓名を自動分割しました（完成ファイルでご確認ください）: {sample}")
        if unsplit_names:
            sample = "、".join(unsplit_names[:5])
            warnings.append(f"姓名を安全に分割できない名前が{len(unsplit_names)}件あります（姓に全文を入力）: {sample}")

    work["kind"] = work["member_id"].map(lambda x: "guest" if is_guest_id(x) else "member")
    work.loc[work["attribute"] == "見学", "kind"] = "visitor"

    unknown = sorted({x for x in work.loc[work["kind"] == "member", "attribute"] if x not in EXPECTED_ATTRIBUTES})
    if unknown:
        warnings.append("想定外または空欄の属性があります: " + "、".join(x or "（空欄）" for x in unknown))

    guests_without_phone = work[(work["kind"] == "guest") & (work["phone"] == "")]
    if not guests_without_phone.empty:
        warnings.append(f"電話番号がないゲストが{len(guests_without_phone)}名います。")

    timestamp = pd.to_datetime(work[columns["timestamp"]], errors="coerce") if "timestamp" in columns else pd.Series(pd.NaT, index=work.index)
    work["_timestamp"] = timestamp
    work["_order"] = range(len(work))
    work = work.sort_values(["_timestamp", "_order"], na_position="first")

    member_dupes = work.loc[work["kind"] == "member", "member_id"]
    duplicated_member_ids = sorted(member_dupes[member_dupes.duplicated(keep=False)].unique())
    if duplicated_member_ids:
        warnings.append("NM会員IDの重複は最新回答を採用しました: " + "、".join(duplicated_member_ids))
    guest_emails = work.loc[(work["kind"] == "guest") & (work["email"] != ""), "email"].str.lower()
    duplicated_emails = sorted(guest_emails[guest_emails.duplicated(keep=False)].unique())
    if duplicated_emails:
        warnings.append("メールアドレスの重複は最新回答を採用しました: " + "、".join(duplicated_emails))

    members = work[work["kind"] == "member"].drop_duplicates("member_id", keep="last")
    guests_with_email = work[(work["kind"] == "guest") & (work["email"] != "")].copy()
    guests_with_email["_email_key"] = guests_with_email["email"].str.lower()
    guests_with_email = guests_with_email.drop_duplicates("_email_key", keep="last")
    guests_without_email = work[(work["kind"] == "guest") & (work["email"] == "")]
    if not guests_without_email.empty:
        warnings.append(f"メールアドレスがないゲストが{len(guests_without_email)}名います（重複判定は行っていません）。")
    visitors = work[work["kind"] == "visitor"]
    result = pd.concat([members, guests_with_email, guests_without_email, visitors], ignore_index=True)
    return result, warnings


def iter_text_cells(ws):
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell, MergedCell) and cell.value not in (None, ""):
                yield cell


def find_label_cell(ws, candidates: Iterable[str], *, exact: bool = False):
    targets = [compact_text(c) for c in candidates]
    for cell in iter_text_cells(ws):
        value = compact_text(cell.value)
        if (exact and value in targets) or (not exact and any(t in value for t in targets)):
            return cell
    return None


def merged_anchor(ws, row: int, column: int):
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row and merged_range.min_col <= column <= merged_range.max_col:
            return ws.cell(merged_range.min_row, merged_range.min_col)
    return ws.cell(row, column)


def cell_after_label(ws, label_cell):
    end_col = label_cell.column
    for merged_range in ws.merged_cells.ranges:
        if label_cell.coordinate in merged_range:
            end_col = merged_range.max_col
            break
    return merged_anchor(ws, label_cell.row, end_col + 1)


def set_next_to_label(ws, labels: Iterable[str], value: Any) -> None:
    label = find_label_cell(ws, labels)
    if label is None:
        raise ValueError("テンプレート内にラベルが見つかりません: " + " / ".join(labels))
    target = cell_after_label(ws, label)
    target.value = value
    if isinstance(value, str):
        # Treat every user-provided string as plain text. This prevents values
        # beginning with =, +, -, @, etc. from becoming Excel formulas.
        target.data_type = "s"


def select_report_sheet(wb):
    required = ["開催日時", "支部名", "主催者名", "会員の参加者", "ゲスト"]
    scored = []
    for index, ws in enumerate(wb.worksheets):
        score = sum(find_label_cell(ws, [label]) is not None for label in required)
        scored.append((score, -index, ws))
    score, _, ws = max(scored, key=lambda item: (item[0], item[1]))
    if score < 4:
        raise ValueError("主催レポートの必要なラベルが揃ったシートを見つけられませんでした。")
    return ws


def find_table(ws, section_labels: Iterable[str], header_aliases: list[list[str]]) -> tuple[int, list[int]]:
    section = find_label_cell(ws, section_labels)
    if section is None:
        raise ValueError("テンプレート内に表見出しが見つかりません: " + " / ".join(section_labels))
    min_col = section.column
    max_col = section.column + len(header_aliases) - 1
    for merged_range in ws.merged_cells.ranges:
        if section.coordinate in merged_range:
            min_col, max_col = merged_range.min_col, merged_range.max_col
            break
    for row in range(section.row + 1, min(section.row + 8, ws.max_row) + 1):
        found_cols: list[int] = []
        for aliases in header_aliases:
            target = None
            for cell in ws.iter_cols(min_col=min_col, max_col=max_col, min_row=row, max_row=row):
                cell = cell[0]
                if not isinstance(cell, MergedCell) and any(compact_text(a) in compact_text(cell.value) for a in aliases):
                    target = cell.column
                    break
            if target is None:
                break
            found_cols.append(target)
        if len(found_cols) == len(header_aliases):
            return row + 1, found_cols
    raise ValueError("表の列見出しを認識できませんでした。")


def copy_row_style(ws, source_row: int, target_row: int, columns: list[int]) -> None:
    for col in columns:
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
    if source_row in ws.row_dimensions:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def write_table(ws, start_row: int, columns: list[int], rows: list[list[Any]]) -> None:
    # Clear values in the existing formatted input area, stopping before another non-empty section.
    max_scan = min(ws.max_row, start_row + 996)
    blank_streak = 0
    end_row = max_scan
    for row in range(start_row, max_scan + 1):
        values = [ws.cell(row, col).value for col in columns]
        if all(v in (None, "") for v in values):
            blank_streak += 1
        else:
            blank_streak = 0
        if blank_streak >= 50 and row >= start_row + max(len(rows), 1):
            end_row = row
            break
    for row in range(start_row, end_row + 1):
        for col in columns:
            cell = ws.cell(row, col)
            if not isinstance(cell, MergedCell) and not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = None
    style_row = start_row
    for offset, values in enumerate(rows):
        target_row = start_row + offset
        if target_row != style_row:
            copy_row_style(ws, style_row, target_row, columns)
        for col, value in zip(columns, values):
            cell = ws.cell(target_row, col)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"


def category_counts(participants: pd.DataFrame, host_branch: str) -> dict[str, int]:
    counts = {key: 0 for key in PRICE_BY_CATEGORY}
    host_key = compact_text(host_branch).removesuffix("支部")
    for _, row in participants.iterrows():
        if row["kind"] == "guest":
            counts["ゲスト"] += 1
        elif row["kind"] == "visitor":
            counts["見学"] += 1
        elif row["attribute"] == "役員":
            branch_key = compact_text(row["branch"]).removesuffix("支部")
            counts["自支部役員" if branch_key and branch_key == host_key else "役員"] += 1
        elif row["attribute"] in counts:
            counts[row["attribute"]] += 1
    return counts


def set_if_not_formula(cell, value: Any) -> None:
    if not (isinstance(cell.value, str) and cell.value.startswith("=")):
        cell.value = value


def write_sales_summary(ws, counts: dict[str, int], venue_expense: int = 0) -> None:
    row_labels = {
        "自支部役員": ["自支部役員"],
        "役員": ["役員(自支部、他支部含)", "役員（自支部、他支部含）", "役員"],
        "準役員": ["準役員"],
        "幹事候補": ["幹事候補(自支部、他支部含)", "幹事候補（自支部、他支部含）", "幹事候補"],
        "会員": ["会員"],
        "ゲスト": ["ゲスト"],
        "見学": ["見学"],
    }
    count_header = find_label_cell(ws, ["参加人数", "人数"], exact=True)
    if count_header is None:
        raise ValueError("売上集計の「参加人数」列が見つかりません。")
    sales_start = count_header.row + 1
    sales_end = min(ws.max_row, sales_start + 12)
    label_columns = range(max(1, count_header.column - 4), count_header.column)

    for category, aliases in row_labels.items():
        label = None
        targets = {compact_text(alias) for alias in aliases}
        for row in range(sales_start, sales_end + 1):
            for col in label_columns:
                cell = ws.cell(row, col)
                if compact_text(cell.value) in targets:
                    label = cell
                    break
            if label is not None:
                break
        if label is None:
            raise ValueError(f"売上集計の「{category}」行が見つかりません。")
        row = label.row
        count_cell = ws.cell(row, count_header.column)
        price_cell = ws.cell(row, count_header.column - 1)
        total_cell = ws.cell(row, count_header.column + 1)
        set_if_not_formula(price_cell, PRICE_BY_CATEGORY[category])
        count_cell.value = counts[category]
        set_if_not_formula(total_cell, PRICE_BY_CATEGORY[category] * counts[category])

    revenue = sum(PRICE_BY_CATEGORY[key] * counts[key] for key in PRICE_BY_CATEGORY)
    financials = {
        "売上の合計": revenue,
        "売上": revenue,
        "本部分": revenue * 0.25,
    }
    for label_text, value in financials.items():
        label = find_label_cell(ws, [label_text], exact=True)
        if label is not None:
            set_if_not_formula(cell_after_label(ws, label), value)

    expense_label = find_label_cell(ws, ["経費(会場費など)", "経費（会場費など）", "経費"])
    expense = float(venue_expense)
    if expense_label is not None:
        expense_cell = cell_after_label(ws, expense_label)
        if not (isinstance(expense_cell.value, str) and expense_cell.value.startswith("=")):
            expense_cell.value = int(venue_expense)
    gross = revenue - revenue * 0.25 - expense
    calculated = {
        "粗利": gross,
        "主催(粗利の60%+経費)": 0 if gross < 0 else gross * 0.6 + expense,
        "事務局長(粗利の40%)": 0 if gross < 0 else gross * 0.4,
    }
    for label_text, value in calculated.items():
        label = find_label_cell(ws, [label_text])
        if label is not None:
            result_cell = cell_after_label(ws, label)
            if "主催" in label_text:
                # The old template formula pays 75% even when gross profit is negative;
                # replace only this incompatible formula with the requested rule.
                result_cell.value = f'=IF({ws.cell(label.row - 1, result_cell.column).coordinate}<0,0,{ws.cell(label.row - 1, result_cell.column).coordinate}*0.6+{ws.cell(label.row - 2, result_cell.column).coordinate})'
            else:
                set_if_not_formula(result_cell, value)


def build_report(
    template_bytes: bytes,
    participants: pd.DataFrame,
    event_date: date,
    branch_name: str,
    organizer_name: str,
    event_mode: str,
    additional_host_officers: int = 0,
    venue_expense: int = 0,
) -> bytes:
    keep_vba = False
    wb = load_workbook(io.BytesIO(template_bytes), data_only=False, keep_vba=keep_vba)
    ws = select_report_sheet(wb)
    # The standard workbook also contains a filled sample sheet. Deliver only the
    # completed report so users do not confuse sample data with the current event.
    for other_ws in list(wb.worksheets):
        if other_ws is not ws:
            wb.remove(other_ws)
    ws.title = "主催レポート"
    wb.active = 0

    set_next_to_label(ws, ["開催日時"], event_date)
    date_cell = cell_after_label(ws, find_label_cell(ws, ["開催日時"]))
    # The template's sample cell may contain a date-time format. Always force a
    # date-only display so 00:00:00 never appears in the completed report.
    date_cell.number_format = 'yyyy"年"m"月"d"日"'
    set_next_to_label(ws, ["支部名"], branch_name)
    set_next_to_label(ws, ["主催者名"], organizer_name)
    included = participants[participants["kind"].isin(["member", "guest"])]
    set_next_to_label(
        ws,
        ["見学を除く総参加者数"],
        int(len(included)) + int(additional_host_officers),
    )
    set_next_to_label(ws, ["開催方式"], event_mode)

    member_start, member_cols = find_table(
        ws,
        ["会員の参加者"],
        [["nm会員id", "ニーズマッチid"], ["姓"], ["名"], ["属性"]],
    )
    guest_start, guest_cols = find_table(
        ws,
        ["ゲスト"],
        [["メールアドレス"], ["姓"], ["名"], ["電話番号"]],
    )
    members = participants[participants["kind"] == "member"]
    guests = participants[participants["kind"] == "guest"]
    write_table(ws, member_start, member_cols, members[["member_id", "last_name", "first_name", "attribute"]].values.tolist())
    write_table(ws, guest_start, guest_cols, guests[["email", "last_name", "first_name", "phone"]].values.tolist())

    counts = category_counts(participants, branch_name)
    counts["自支部役員"] += int(additional_host_officers)
    write_sales_summary(ws, counts, int(venue_expense))
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def main() -> None:
    import streamlit as st

    st.set_page_config(
        page_title="NM主催レポート自動作成システム",
        page_icon="📊",
        layout="centered",
        initial_sidebar_state="collapsed",
    )
    st.markdown(
        """
        <style>
        :root {
            --nm-green: #006f3f;
            --nm-green-dark: #005a34;
            --nm-lime: #95cf16;
            --nm-ink: #1f2d28;
            --nm-muted: #65736e;
            --nm-border: #dce8e1;
            --nm-surface: #f5f9f7;
        }
        .stApp { background: #ffffff; color: var(--nm-ink); }
        header[data-testid="stHeader"] { background: transparent; }
        .block-container {
            max-width: 980px;
            padding-top: 1.4rem;
            padding-bottom: 4rem;
        }
        .nm-hero {
            display: flex;
            align-items: center;
            gap: 24px;
            padding: 24px 30px;
            border-radius: 18px;
            background: linear-gradient(120deg, #006f3f 0%, #00804a 100%);
            box-shadow: 0 12px 34px rgba(0, 88, 50, 0.18);
            overflow: hidden;
            position: relative;
        }
        .nm-hero::after {
            content: "";
            position: absolute;
            width: 180px;
            height: 180px;
            border-radius: 50%;
            background: rgba(149, 207, 22, 0.15);
            right: -52px;
            top: -70px;
        }
        .nm-logo-wrap {
            width: 112px;
            height: 94px;
            flex: 0 0 auto;
            background: #fff;
            border-radius: 14px;
            display: flex;
            align-items: center;
            justify-content: center;
            box-shadow: 0 5px 16px rgba(0,0,0,0.14);
            overflow: hidden;
        }
        .nm-logo-wrap img { width: 104px; height: 92px; object-fit: cover; }
        .nm-hero-copy { position: relative; z-index: 1; }
        .nm-eyebrow {
            color: #dff5a8;
            font-size: 0.82rem;
            font-weight: 700;
            letter-spacing: 0.14em;
            margin-bottom: 7px;
        }
        .nm-hero h1 {
            color: #fff;
            font-size: clamp(1.45rem, 3.2vw, 2.1rem);
            line-height: 1.3;
            margin: 0;
            letter-spacing: 0.02em;
        }
        br.nm-mobile-break { display: none; }
        .nm-intro {
            margin: 22px 2px 28px;
            padding: 18px 22px;
            border-left: 5px solid var(--nm-lime);
            border-radius: 6px 14px 14px 6px;
            background: var(--nm-surface);
            color: #34443e;
            font-size: 1rem;
            line-height: 1.8;
        }
        .nm-step {
            display: flex;
            align-items: center;
            gap: 12px;
            margin: 6px 0 14px;
        }
        .nm-step-number {
            width: 34px;
            height: 34px;
            border-radius: 50%;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            background: var(--nm-green);
            color: #fff;
            font-weight: 800;
            box-shadow: 0 4px 10px rgba(0, 111, 63, 0.18);
        }
        .nm-step h2 { font-size: 1.16rem; margin: 0; color: var(--nm-ink); }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-color: var(--nm-border);
            border-radius: 16px;
            box-shadow: 0 5px 18px rgba(18, 61, 42, 0.06);
            background: #fff;
        }
        div[data-testid="stFileUploaderDropzone"] {
            border: 1.5px dashed #9db9aa;
            border-radius: 12px;
            background: #f8fbf9;
        }
        .stButton > button, .stDownloadButton > button, .stFormSubmitButton > button {
            min-height: 50px;
            border-radius: 12px;
            border: 0;
            font-weight: 700;
            letter-spacing: 0.03em;
            background: var(--nm-green);
            color: #fff;
            box-shadow: 0 7px 16px rgba(0, 111, 63, 0.18);
        }
        .stButton > button:hover, .stDownloadButton > button:hover, .stFormSubmitButton > button:hover {
            background: var(--nm-green-dark);
            color: #fff;
            border: 0;
        }
        .nm-note {
            color: var(--nm-muted);
            font-size: 0.82rem;
            line-height: 1.65;
            text-align: center;
            margin: 12px 0 4px;
        }
        @media (max-width: 640px) {
            .block-container { padding: 0.8rem 0.85rem 3rem; }
            .nm-hero { padding: 18px; gap: 14px; border-radius: 14px; }
            .nm-logo-wrap { width: 78px; height: 70px; border-radius: 10px; }
            .nm-logo-wrap img { width: 76px; height: 68px; }
            .nm-eyebrow { font-size: 0.68rem; margin-bottom: 4px; }
            .nm-hero h1 { font-size: 1.18rem; }
            br.nm-mobile-break { display: block; }
            .nm-intro { margin-top: 16px; padding: 14px 16px; font-size: 0.92rem; }
            .nm-step h2 { font-size: 1.02rem; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    logo_path = Path(__file__).parent / "assets" / "needs-match-logo.png"
    logo_data = base64.b64encode(logo_path.read_bytes()).decode("ascii") if logo_path.exists() else ""
    logo_html = f'<img src="data:image/png;base64,{logo_data}" alt="Needs Match ロゴ">' if logo_data else "NM"
    st.markdown(
        f"""
        <section class="nm-hero">
            <div class="nm-logo-wrap">{logo_html}</div>
            <div class="nm-hero-copy">
                <div class="nm-eyebrow">NEEDS MATCH REPORT ASSISTANT</div>
                <h1>NM主催レポート<br class="nm-mobile-break">自動作成システム</h1>
            </div>
        </section>
        <div class="nm-intro">
            月例会のアンケートExcelをアップロードするだけで、参加者情報と売上を自動集計し、主催レポートを作成します。
        </div>
        """,
        unsafe_allow_html=True,
    )

    def get_secret_value(key: str, default: Any = None) -> Any:
        try:
            return st.secrets.get(key, default)
        except (FileNotFoundError, KeyError):
            return default

    def get_user_value(key: str) -> str:
        try:
            value = st.user.get(key, "")
        except AttributeError:
            value = getattr(st.user, key, "")
        return normalize_text(value)

    allowed_email_config = get_secret_value("ALLOWED_EMAILS", [])
    if isinstance(allowed_email_config, str):
        allowed_emails = {
            email.strip().lower()
            for email in re.split(r"[,;\n]+", allowed_email_config)
            if email.strip()
        }
    else:
        allowed_emails = {normalize_text(email).lower() for email in allowed_email_config if normalize_text(email)}

    auth_config = get_secret_value("auth", {})
    auth_is_configured = bool(
        auth_config
        and auth_config.get("redirect_uri")
        and auth_config.get("cookie_secret")
        and auth_config.get("client_id")
        and auth_config.get("client_secret")
        and auth_config.get("server_metadata_url")
    )

    if not auth_is_configured:
        st.markdown(
            '<div class="nm-step"><span class="nm-step-number">🔒</span><h2>Googleログイン設定</h2></div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            st.error("Googleログインの設定がまだ完了していません。管理者にお問い合わせください。")
            st.caption("Streamlit CloudのSecretsに、Googleログイン情報と許可メール一覧を設定すると利用できます。")
            st.code(
                """[auth]
redirect_uri = "https://あなたのアプリURL.streamlit.app/oauth2callback"
cookie_secret = "長くてランダムな文字列"
client_id = "Google Cloudで発行したClient ID"
client_secret = "Google Cloudで発行したClient Secret"
server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"

ALLOWED_EMAILS = [
  "with.info0827@gmail.com"
]""",
                language="toml",
            )
        st.stop()

    if not st.user.is_logged_in:
        st.markdown(
            '<div class="nm-step"><span class="nm-step-number">🔒</span><h2>Googleでログイン</h2></div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            st.markdown("このシステムは許可されたテスト利用者専用です。Googleアカウントでログインしてください。")
            st.button("Googleでログイン", type="primary", on_click=st.login, use_container_width=True)
        st.stop()

    user_email = get_user_value("email").lower()
    user_name = get_user_value("name") or user_email
    if not user_email or user_email not in allowed_emails:
        st.markdown(
            '<div class="nm-step"><span class="nm-step-number">🚫</span><h2>利用許可がありません</h2></div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            st.error("このGoogleアカウントは現在、このシステムの利用許可リストに登録されていません。")
            if user_email:
                st.write(f"ログイン中のメールアドレス：{user_email}")
            st.caption("テスト期間が終了した場合、管理者が許可リストからメールアドレスを削除すると利用できなくなります。")
            st.button("ログアウト", on_click=st.logout, use_container_width=True)
        st.stop()

    login_info_col, logout_col = st.columns([4, 1])
    with login_info_col:
        st.caption(f"{user_name}（{user_email}）でログイン中")
    with logout_col:
        st.button("ログアウト", on_click=st.logout, use_container_width=True)

    if "upload_nonce" not in st.session_state:
        st.session_state["upload_nonce"] = 0

    def invalidate_generated_report() -> None:
        st.session_state.pop("generated_report", None)
        st.session_state.pop("generated_filename", None)
        st.session_state.pop("generated_summary", None)

    def clear_work_data() -> None:
        upload_key = f"survey_upload_{st.session_state.get('upload_nonce', 0)}"
        st.session_state.pop(upload_key, None)
        for key in (
            "event_date_input",
            "venue_mode_input",
            "branch_name_input",
            "organizer_name_input",
            "host_officer_input",
            "venue_expense_input",
        ):
            st.session_state.pop(key, None)
        invalidate_generated_report()
        st.session_state["upload_nonce"] = int(st.session_state.get("upload_nonce", 0)) + 1
        st.session_state["data_cleared"] = True
        gc.collect()

    if st.session_state.pop("data_cleared", False):
        st.success("アップロードデータと作成済みレポートをメモリから消去しました。")

    st.markdown(
        '<div class="nm-step"><span class="nm-step-number">1</span><h2>アンケートをアップロード</h2></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        st.markdown(
            """
            **Excelファイルをここへドラッグ＆ドロップ**  
            Finderからアンケートファイルをつかみ、下のアップロード枠の上で離してください。枠をクリックしてファイルを選ぶこともできます。
            """
        )
        survey_file = st.file_uploader(
            "月例会アンケートの回答データをアップロード",
            type=["csv", "xlsx", "xlsm"],
            help="Finderからドラッグ＆ドロップするか、アップロード枠をクリックしてファイルを選択してください。",
            key=f"survey_upload_{st.session_state['upload_nonce']}",
            on_change=invalidate_generated_report,
        )
        st.caption("CSV・Excel（XLSX / XLSM）、最大10MB。主催レポートの標準テンプレートはシステムに内蔵されています。")

    st.markdown(
        '<div class="nm-step" style="margin-top:26px"><span class="nm-step-number">2</span><h2>開催情報を入力</h2></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        date_col, mode_col = st.columns(2, gap="large")
        with date_col:
            event_date = st.date_input(
                "開催日", value=date.today(), key="event_date_input", on_change=invalidate_generated_report
            )
        with mode_col:
            event_mode = st.radio(
                "会場", ["ネット", "リアル"], horizontal=True,
                key="venue_mode_input", on_change=invalidate_generated_report,
            )
        branch_col, organizer_col = st.columns(2, gap="large")
        with branch_col:
            branch_name = st.text_input(
                "支部名", placeholder="例：ニーズマッチ支部",
                key="branch_name_input", on_change=invalidate_generated_report,
            )
        with organizer_col:
            organizer_name = st.text_input(
                "主催者名", placeholder="例：山田花子",
                key="organizer_name_input", on_change=invalidate_generated_report,
            )
        officer_col, expense_col = st.columns(2, gap="large")
        with officer_col:
            additional_host_officers = st.number_input(
                "アンケートに含まれない自支部役員の参加人数",
                min_value=0,
                value=0,
                step=1,
                help="アンケート回答に載っていない自支部役員のみ入力してください。アンケートに載っている人を重ねて入力すると二重集計になります。",
                key="host_officer_input",
                on_change=invalidate_generated_report,
            )
            st.caption("自支部役員と総参加者数へ加算されます。")
        with expense_col:
            if event_mode == "リアル":
                venue_expense = st.number_input(
                    "会場費（円）",
                    min_value=0,
                    value=0,
                    step=1000,
                    help="会場へ支払う金額を円単位で入力してください。主催レポートの経費欄へ反映されます。",
                    key="venue_expense_input",
                    on_change=invalidate_generated_report,
                )
                st.caption("主催レポートの「経費（会場費など）」へ反映されます。")
            else:
                venue_expense = 0
                st.info("ネット開催のため、会場費は0円です。")

    st.markdown(
        '<div class="nm-step" style="margin-top:26px"><span class="nm-step-number">3</span><h2>レポートを作成</h2></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        st.markdown("アップロードしたデータと開催情報を確認し、完成版の主催レポートを作成します。")
        create_clicked = st.button("主催レポートを作成する", type="primary", use_container_width=True)
        st.markdown(
            '<div class="nm-note">アップロードしたファイルは保存領域やデータベースへ保存せず、処理中のみメモリに保持します。利用データのキャッシュも行いません。</div>',
            unsafe_allow_html=True,
        )

    if create_clicked:
        invalidate_generated_report()
        if survey_file is None:
            st.error("月例会アンケートの回答データをアップロードしてください。")
            return
        if not branch_name.strip() or not organizer_name.strip():
            st.error("支部名と主催者名を入力してください。")
            return
        try:
            survey = read_survey(survey_file)
            participants, warnings = prepare_participants(survey, event_date)
            for message in warnings:
                st.warning(message)
            if participants.empty:
                st.error("指定した開催日の参加者が見つかりませんでした。参加日と開催日をご確認ください。")
                return
            template_path = Path(__file__).parent / "assets" / "report_template.xlsx"
            if not template_path.exists():
                raise FileNotFoundError("標準の主催レポートテンプレートが見つかりません。")
            report = build_report(
                template_path.read_bytes(),
                participants,
                event_date,
                branch_name.strip(),
                organizer_name.strip(),
                event_mode,
                int(additional_host_officers),
                int(venue_expense),
            )
            counts = category_counts(participants, branch_name)
            counts["自支部役員"] += int(additional_host_officers)
            st.session_state["generated_report"] = report
            st.session_state["generated_filename"] = f"主催レポート_{event_date.isoformat()}.xlsx"
            st.session_state["generated_summary"] = (
                f"会員 {int((participants['kind'] == 'member').sum())}名 / "
                f"自支部役員（別入力） {int(additional_host_officers)}名 / "
                f"ゲスト {int((participants['kind'] == 'guest').sum())}名 / "
                f"見学 {counts['見学']}名 / 会場費 {int(venue_expense):,}円"
            )
        except Exception:
            invalidate_generated_report()
            st.error("ファイルを処理できませんでした。ファイル形式・必須項目・開催日をご確認ください。")
            st.caption("解決しない場合は、個人情報を含まない画面のスクリーンショットを管理者へお送りください。")

    if st.session_state.get("generated_report") is not None:
        st.success("主催レポートを作成しました。")
        st.write(st.session_state.get("generated_summary", ""))
        st.download_button(
            "完成したExcelをダウンロード",
            data=st.session_state["generated_report"],
            file_name=st.session_state.get("generated_filename", "主催レポート.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.info("ダウンロード後は、下のボタンを押すとアップロードデータと作成済みレポートをメモリから消去できます。")
        st.button(
            "作業を終了してデータを消去",
            on_click=clear_work_data,
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
