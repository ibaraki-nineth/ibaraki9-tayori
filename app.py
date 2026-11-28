import datetime
import io
import math
import os
import platform
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string, get_column_letter
import pandas as pd
import streamlit as st

# ==========================================
# 定数・マッピング定義
# ==========================================
SHEET_RESPONSE_NAME = "フォームの回答 1"

# 担当マッピング（先頭番号または部分一致で判定）
# (報告・メイン転記先セル, 予定転記先セル)
ROLE_CELL_MAP = {
    "01)": ("J14", None),   # 01)団委員長会・地区協議会
    "02)": ("J19", None),   # 02)社会連携委員会（旧行事委員会）
    "03)": ("J30", None),   # 03)組織拡充委員会（国際委員会）
    "04)": ("N14", None),   # 04)成人サポート委員会（旧指導者委員会）
    "05)": ("N26", None),   # 05)プログラム委員会（旧スカウト委員会）
    "06)": ("N34", None),   # 06)総務委員会
    "07)": ("K41", None),   # 07)育成会
    "08)": ("A29", "E29"),  # 08)ビーバー隊（報告: A29, 予定: E29）
    "09)": ("A2", "E2"),    # 09)カブ隊（報告: A2, 予定: E2）
    "10)": ("S2", "W2"),    # 10)ボーイ隊（報告: S2, 予定: W2）
    "11)": ("S31", "W31"),  # 11)ベンチャー隊・ローバー隊（報告: S31, 予定: W31）
}

# 雛型における各転記セルの結合範囲と文字数基準
CELL_AREA_CONFIG = {
    "A2":  {"range": "A2:D20",   "default_pt": 8.5},
    "E2":  {"range": "E2:H20",   "default_pt": 9.0},
    "A29": {"range": "A29:D47",  "default_pt": 9.0},
    "E29": {"range": "E29:H47",  "default_pt": 9.0},
    "J14": {"range": "J14:M17",  "default_pt": 8.0},
    "J19": {"range": "J19:M28",  "default_pt": 9.0},
    "J30": {"range": "J30:M40",  "default_pt": 9.0},
    "N14": {"range": "N14:Q24",  "default_pt": 9.0},
    "N26": {"range": "N26:Q32",  "default_pt": 9.0},
    "N34": {"range": "N34:Q40",  "default_pt": 9.0},
    "K41": {"range": "K41:Q47",  "default_pt": 8.5},
    "S2":  {"range": "S2:V22",   "default_pt": 9.0},
    "W2":  {"range": "W2:Z22",   "default_pt": 9.0},
    "S31": {"range": "S31:V47",  "default_pt": 8.5},
    "W31": {"range": "W31:Z47",  "default_pt": 8.0},
}


# ==========================================
# データ整形・抽出ロジック
# ==========================================
def normalize_month_str(val) -> str:
    """'11月', '11', '2026年11月' などから '11月' に正規化する"""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    m = re.search(r"(\d{1,2})\s*月?", s)
    if m:
        return f"{int(m.group(1))}月"
    return s


def format_event_date(val) -> str:
    """活動予定日の日付表記を完成版（例: 11/8）に整える"""
    if pd.isna(val) or str(val).strip() == "":
        return ""
    if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
        return f"{val.month}/{val.day}"
    s = str(val).strip()
    # YYYY-MM-DD や YYYY/MM/DD の場合
    m = re.search(r"(?:\d{4}[-/年])?(\d{1,2})[-/月](\d{1,2})日?", s)
    if m:
        return f"{int(m.group(1))}/{int(m.group(2))}"
    return s


def build_schedule_text(row: pd.Series) -> str:
    """
    「予定」列と「活動予定日①〜③」「タイトル①〜③」「場所①〜③」を統合し、
    完成版レイアウト（・MM/DD タイトル＠場所）に整形する
    """
    lines = []

    # 1. 構造化予定①〜③の抽出
    for idx in ["①", "②", "③"]:
        col_date = f"活動予定日{idx}"
        col_title = f"タイトル{idx}"
        col_place = f"場所{idx}"

        d_val = format_event_date(row.get(col_date, ""))
        t_val = str(row.get(col_title, "")).strip() if pd.notna(row.get(col_title, "")) else ""
        p_val = str(row.get(col_place, "")).strip() if pd.notna(row.get(col_place, "")) else ""

        if d_val or t_val or p_val:
            item = "・"
            if d_val:
                item += f"{d_val} "
            if t_val:
                item += t_val
            if p_val:
                item += f"＠{p_val}"
            lines.append(item.strip())

    # 2. 自由記述の「予定」列
    free_sched = row.get("予定", "")
    if pd.notna(free_sched) and str(free_sched).strip():
        free_text = str(free_sched).strip()
        # すでに同じタイトルが含まれていなければ追記
        if not lines:
            lines.append(free_text)
        else:
            joined_structured = "\n".join(lines)
            for line in free_text.splitlines():
                clean_line = line.strip()
                if clean_line and clean_line not in joined_structured:
                    lines.append(clean_line)

    return "\n".join(lines)


def build_report_text(row: pd.Series) -> str:
    """「報告」列のテキストを整形する（委員会等で予定欄のみ入力がある場合のフォールバック含む）"""
    rep = row.get("報告", "")
    rep_str = str(rep).strip() if pd.notna(rep) else ""
    return rep_str


def extract_monthly_data(df: pd.DataFrame, target_month: int) -> dict:
    """
    対象月の回答を抽出し、担当ごとの最新回答（同一担当が複数回送信した場合はタイムスタンプ最新を優先、
    または追記）をマッピングする。
    """
    target_month_label = f"{target_month}月"

    # 列名の前後空白・隅付き括弧【】・注釈を除去して正規化
    df = df.copy()
    cleaned_cols = []
    for c in df.columns:
        col_name = re.sub(r"[【】]", "", str(c)).strip()
        if col_name.startswith("予定"):
            col_name = "予定"
        cleaned_cols.append(col_name)
    df.columns = cleaned_cols

    if "タイムスタンプ" in df.columns:
        df["タイムスタンプ"] = pd.to_datetime(df["タイムスタンプ"], errors="coerce")
        df = df.sort_values("タイムスタンプ", ascending=True)

    df["_norm_month"] = df["何月号？"].apply(normalize_month_str)
    filtered = df[df["_norm_month"] == target_month_label].copy()

    # セル座標 -> テキストリスト
    cell_texts = {cfg_cell: [] for cfg_cell in CELL_AREA_CONFIG.keys()}

    for _, row in filtered.iterrows():
        role_raw = str(row.get("担当", "")).strip()
        if not role_raw:
            continue

        matched_key = None
        for prefix in ROLE_CELL_MAP.keys():
            if role_raw.startswith(prefix):
                matched_key = prefix
                break

        if not matched_key:
            continue

        report_cell, schedule_cell = ROLE_CELL_MAP[matched_key]
        report_txt = build_report_text(row)
        schedule_txt = build_schedule_text(row)

        if schedule_cell is None:
            # 委員会・育成会など1枠構成の担当：報告と予定があれば両方まとめる
            combined_parts = []
            if report_txt:
                combined_parts.append(report_txt)
            if schedule_txt:
                combined_parts.append(schedule_txt)
            combined = "\n".join(combined_parts).strip()
            if combined:
                # 同一担当の再投稿がある場合は最新回答で上書き（複数投稿を結合したい場合はappendに変更可）
                cell_texts[report_cell] = [combined]
        else:
            # 隊（BVS, CS, BS, VS/RS）：報告と予定を左右の枠へ分離配置
            if report_txt:
                cell_texts[report_cell] = [report_txt]
            if schedule_txt:
                cell_texts[schedule_cell] = [schedule_txt]

    return {k: "\n".join(v).strip() for k, v in cell_texts.items()}, len(filtered)


# ==========================================
# 自動レイアウト調整ロジック（文字サイズ・行高さ）
# ==========================================
def calculate_font_size(text: str) -> float:
    """
    要件に基づく文字数別フォントサイズ判定
    - 0〜250文字   -> 10pt
    - 251〜450文字 -> 9pt
    - 451〜700文字 -> 8pt
    - 701文字以上  -> 7pt
    """
    length = len(text)
    if length <= 250:
        return 10.0
    elif length <= 450:
        return 9.0
    elif length <= 700:
        return 8.0
    else:
        return 7.0


def get_merged_dimensions(ws, cell_range: str):
    """結合セル範囲の合計列幅（文字数換算）と対象行リストを取得"""
    start_str, end_str = cell_range.split(":")
    start_col = column_index_from_string(re.sub(r"\d+", "", start_str))
    end_col = column_index_from_string(re.sub(r"\d+", "", end_str))
    start_row = int(re.sub(r"[A-Z]+", "", start_str))
    end_row = int(re.sub(r"[A-Z]+", "", end_str))

    total_width = 0.0
    for c in range(start_col, end_col + 1):
        col_letter = get_column_letter(c)
        w = ws.column_dimensions[col_letter].width
        total_width += w if w is not None else 8.66

    rows = list(range(start_row, end_row + 1))
    return total_width, rows


def estimate_required_height(text: str, total_col_width: float, font_size: float) -> float:
    """
    全角・半角を考慮した折り返し行数を算出し、必要なポイント高さを計算する
    """
    if not text:
        return 0.0

    # Excel列幅1単位 ≒ 半角1文字（11pt基準）。Meiryoフォントサイズ比率で1行あたりの全角換算文字数を算出
    scale = 11.0 / font_size
    # 安全マージン(0.88)を掛けて1行に収まる半角単位幅を計算
    effective_half_chars_per_line = max(10.0, total_col_width * scale * 0.88)

    total_visual_lines = 0
    for paragraph in text.split("\n"):
        if not paragraph:
            total_visual_lines += 1
            continue
        # 全角は幅2.0、半角は幅1.0としてカウント
        half_width_len = sum(2.0 if ord(ch) > 127 else 1.0 for ch in paragraph)
        lines_for_para = max(1, math.ceil(half_width_len / effective_half_chars_per_line))
        total_visual_lines += lines_for_para

    # 1行あたりの高さ（Meiryoの行間余裕1.38倍 + 上下余白6pt）
    line_height_pt = font_size * 1.38
    return total_visual_lines * line_height_pt + 6.0


def apply_auto_layout(ws, cell_coord: str, text: str):
    """
    セルにテキストを設定し、以下を自動適用する：
    1. wrap_text=True, vertical='top'
    2. 文字数に応じたフォントサイズ設定（さらに枠高さを超える場合は段階縮小）
    3. それでも収まらない場合は結合範囲内の行高さを自動拡張
    """
    cell = ws[cell_coord]
    cell.value = text

    # 既存フォント名・色を維持しつつサイズ調整
    base_font_name = cell.font.name if (cell.font and cell.font.name) else "Meiryo"
    base_font_color = cell.font.color if (cell.font and cell.font.color) else None

    font_size = calculate_font_size(text)

    cfg = CELL_AREA_CONFIG.get(cell_coord)
    if cfg and text:
        total_width, rows = get_merged_dimensions(ws, cfg["range"])
        current_total_height = sum(
            (ws.row_dimensions[r].height if ws.row_dimensions[r].height is not None else 18.75)
            for r in rows
        )

        # まず文字数基準のフォントサイズで収まるか判定し、溢れる場合は最小6.5ptまで微調整
        req_height = estimate_required_height(text, total_width, font_size)
        while req_height > current_total_height and font_size > 6.5:
            font_size = round(font_size - 0.5, 1)
            req_height = estimate_required_height(text, total_width, font_size)

        # 最小フォントサイズでも高さが不足する場合は行高さを自動拡張して文字切れを完全に防ぐ
        if req_height > current_total_height:
            extra_per_row = (req_height - current_total_height) / len(rows)
            for r in rows:
                orig_h = ws.row_dimensions[r].height if ws.row_dimensions[r].height is not None else 18.75
                ws.row_dimensions[r].height = round(orig_h + extra_per_row + 0.5, 2)

    cell.font = Font(
        name=base_font_name,
        size=font_size,
        bold=False,
        color=base_font_color,
    )
    cell.alignment = Alignment(
        horizontal=cell.alignment.horizontal if (cell.alignment and cell.alignment.horizontal) else "left",
        vertical="top",
        wrap_text=True,
    )


# ==========================================
# Excel & PDF 生成処理
# ==========================================
def generate_newsletter_files(
    template_bytes: bytes,
    response_bytes: bytes,
    target_year: int,
    target_month: int,
    issue_number: str = "",
    issue_date_str: str = "",
):
    """
    雛型Excelと回答Excelから、完成版ExcelとPDFのバイトデータを生成する
    """
    # 1. 回答データ読み込み
    df_resp = pd.read_excel(io.BytesIO(response_bytes), sheet_name=SHEET_RESPONSE_NAME)
    mapped_texts, matched_count = extract_monthly_data(df_resp, target_month)

    # 2. 雛型Excel読み込み（書式・結合・色・罫線・フォント・シート構成を完全維持）
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb.active

    # 外部リンク数式がエラー表示になるセルのクリーンアップ（必要に応じて発行情報反映）
    if issue_number.strip():
        ws["T24"].value = issue_number.strip()
    elif isinstance(ws["T24"].value, str) and "[1]" in ws["T24"].value:
        # 2026年10月=第442号 基準での自動号数算出
        auto_no = 442 + (target_year - 2026) * 12 + (target_month - 10)
        ws["T24"].value = f"第{auto_no}号"

    if issue_date_str.strip():
        ws["U25"].value = issue_date_str.strip()

    # 3. 各担当セルへの転記＆自動レイアウト適用
    for cell_coord in CELL_AREA_CONFIG.keys():
        text_val = mapped_texts.get(cell_coord, "")
        apply_auto_layout(ws, cell_coord, text_val)

    # 印刷設定の最適化（1ページ横×1ページ縦に収める）
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    # 4. 一時ディレクトリにExcel保存 & PDF変換
    base_filename = f"茨９たより_{target_year}_{target_month:02d}"
    xlsx_filename = f"{base_filename}.xlsx"
    pdf_filename = f"{base_filename}.pdf"

    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, xlsx_filename)
        pdf_path = os.path.join(tmpdir, pdf_filename)
        wb.save(xlsx_path)

        with open(xlsx_path, "rb") as f:
            xlsx_out_bytes = f.read()

        pdf_out_bytes = convert_excel_to_pdf(xlsx_path, pdf_path, tmpdir)

    return xlsx_filename, xlsx_out_bytes, pdf_filename, pdf_out_bytes, mapped_texts, matched_count


def convert_excel_to_pdf(xlsx_path: str, pdf_path: str, out_dir: str):
    """
    Excelファイルを同名PDFへ変換する。
    Windows環境ではExcel COM (pywin32)、Linux/macOS環境ではLibreOfficeを使用する。
    """
    system_name = platform.system()

    # 方法1: Windows Excel COM (最もレイアウト再現性が高い)
    if system_name == "Windows":
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            wb_com = excel.Workbooks.Open(os.path.abspath(xlsx_path))
            try:
                wb_com.ExportAsFixedFormat(0, os.path.abspath(pdf_path))
            finally:
                wb_com.Close(False)
                excel.Quit()
                pythoncom.CoUninitialize()

            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f:
                    return f.read()
        except Exception:
            pass

    # 方法2: LibreOffice (Streamlit Cloud / Linux / Mac / Windows LibreOffice)
    soffice_cmd = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice_cmd:
        try:
            subprocess.run(
                [
                    soffice_cmd,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    out_dir,
                    xlsx_path,
                ],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=60,
            )
            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f:
                    return f.read()
        except Exception:
            pass

    return None


# ==========================================
# Streamlit UI
# ==========================================
def main():
    st.set_page_config(
        page_title="茨９たより 自動作成ツール",
        page_icon="⚜️",
        layout="centered",
    )

    st.title("⚜️ 茨９たより 自動作成ツール")
    st.caption("ボーイスカウト大阪連盟 茨木第9団 月刊ニュースレター自動生成システム")
    st.divider()

    # 1. 回答ファイル選択
    uploaded_response = st.file_uploader(
        "① 回答ファイル選択（Googleフォーム回答Excel）",
        type=["xlsx"],
        help="シート名「フォームの回答 1」を含むExcelファイルを選択してください。",
    )

    # 2. テンプレート選択（ローカルに同名雛型があれば自動検出オプションも提供）
    default_tpl_path = Path("茨９たより_雛型.xlsx")
    use_local_tpl = False
    if default_tpl_path.exists():
        use_local_tpl = st.checkbox(
            f"同フォルダ内のテンプレート（{default_tpl_path.name}）をそのまま使用する",
            value=True,
        )

    uploaded_template = None
    if not use_local_tpl:
        uploaded_template = st.file_uploader(
            "② テンプレート選択（茨９たより_雛型.xlsx）",
            type=["xlsx"],
            help="レイアウトの元となる「茨９たより_雛型.xlsx」を選択してください。",
        )

    # 3. 対象月選択
    st.subheader("③ 対象月選択")
    col1, col2 = st.columns(2)
    today = datetime.date.today()
    with col1:
        target_year = st.selectbox(
            "対象年",
            options=list(range(2025, 2031)),
            index=list(range(2025, 2031)).index(today.year) if today.year in range(2025, 2031) else 1,
        )
    with col2:
        target_month = st.selectbox(
            "対象月（何月号？）",
            options=list(range(1, 13)),
            index=today.month - 1,
            format_func=lambda m: f"{m}月（{m}月号）",
        )

    with st.expander("オプション設定（号数・発行日の上書き）", expanded=False):
        auto_no = 442 + (target_year - 2026) * 12 + (target_month - 10)
        issue_number = st.text_input("号数（空欄で自動計算）", value=f"第{auto_no}号")
        issue_date_str = st.text_input(
            "発行日（空欄で雛型のまま）",
            value=f"{target_year}/{target_month:02d}/25",
        )

    st.divider()

    # 4. たより生成ボタン
    if st.button("たより生成", type="primary", use_container_width=True):
        if uploaded_response is None:
            st.error("回答ファイル（Excel）を選択してください。")
            return

        if use_local_tpl and default_tpl_path.exists():
            template_bytes = default_tpl_path.read_bytes()
        elif uploaded_template is not None:
            template_bytes = uploaded_template.read()
        else:
            st.error("テンプレートファイル（茨９たより_雛型.xlsx）を選択してください。")
            return

        with st.spinner(f"{target_year}年{target_month}月号の「茨９たより」を生成中..."):
            try:
                (
                    xlsx_filename,
                    xlsx_bytes,
                    pdf_filename,
                    pdf_bytes,
                    mapped_texts,
                    matched_count,
                ) = generate_newsletter_files(
                    template_bytes=template_bytes,
                    response_bytes=uploaded_response.read(),
                    target_year=target_year,
                    target_month=target_month,
                    issue_number=issue_number,
                    issue_date_str=issue_date_str,
                )
            except Exception as e:
                st.error(f"生成処理中にエラーが発生しました: {e}")
                return

        if matched_count == 0:
            st.warning(f"「何月号？ ＝ {target_month}月」に該当する回答データが0件でした。空欄レイアウトで出力しています。")
        else:
            st.success(f"生成完了！（対象月「{target_month}月」の抽出レコード数: {matched_count}件）")

        # ダウンロードボタン表示
        dl_col1, dl_col2 = st.columns(2)
        with dl_col1:
            st.download_button(
                label=f"📥 Excelダウンロード ({xlsx_filename})",
                data=xlsx_bytes,
                file_name=xlsx_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with dl_col2:
            if pdf_bytes is not None:
                st.download_button(
                    label=f"📄 PDFダウンロード ({pdf_filename})",
                    data=pdf_bytes,
                    file_name=pdf_filename,
                    mime="application/pdf",
                    use_container_width=True,
                )
            else:
                st.info("PDF自動変換にはWindows版ExcelまたはLibreOfficeが必要です（Excelファイルは正常に出力されています）。")

        # 転記内容プレビュー
        with st.expander("転記内容・自動フォントサイズ確認", expanded=True):
            preview_rows = []
            for cell_coord, txt in mapped_texts.items():
                preview_rows.append(
                    {
                        "セル": cell_coord,
                        "文字数": len(txt),
                        "適用フォント": f"{calculate_font_size(txt)}pt" if txt else "-",
                        "転記テキスト（先頭60文字）": txt.replace("\n", " / ")[:60] if txt else "（該当データなし）",
                    }
                )
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
