import streamlit as st
import os
import re
import io
from datetime import datetime
import colorsys
import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt

# ========== 全域設定（保留你的設定） ==========

FONT_NAME = "Montserrat"  # 全檔統一字型
FONT_SIZE_PT = 6          # 數字用字級
TEXT_FONT_SIZE_PT = 5     # 純文字用字級
SHEET_NAME = "For overall page"  # Excel 工作表名稱
NA_TOKENS = {"", "-", "N/A", "NA", "na", "n/a"}
DASH_TOKENS = {"-", "–"}  # 專門統一 dash 灰色用


# ========== 共用工具：Excel 日期偵測 ==========

def extract_latest_date(ws):
    """
    從整個 Sheet 自動找出最新日期，回傳字串格式 MM/DD/YYYY。
    """
    date_candidates = []

    for row in ws.iter_rows(values_only=True):
        for v in row:
            if isinstance(v, datetime):
                date_candidates.append(v.date())
            elif isinstance(v, str):
                s = v.strip()
                # YYYY/MM/DD or YYYY-MM-DD
                m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
                if m:
                    try:
                        yyyy, mm, dd = map(int, m.groups())
                        date_candidates.append(datetime(yyyy, mm, dd).date())
                    except Exception:
                        pass

                # MM/DD/YYYY or MM-DD-YYYY
                m2 = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
                if m2:
                    try:
                        mm, dd, yyyy = map(int, m2.groups())
                        date_candidates.append(datetime(yyyy, mm, dd).date())
                    except Exception:
                        pass

    if not date_candidates:
        return None

    latest = max(date_candidates)
    return latest.strftime("%m/%d/%Y")


# ========== 數值工具：百分比解析 ==========

def parse_percentage(value):
    if value is None:
        return None

    if isinstance(value, str):
        v = value.strip()
        if v.endswith('%'):
            v = v[:-1].strip()

        m = re.search(r"[-+]?\d*\.?\d+", v)
        if not m:
            return None

        try:
            num = float(m.group())
        except Exception:
            return None
    else:
        try:
            num = float(value)
        except Exception:
            return None

    # 如果是 0~1，視為小數形式
    if 0 <= num <= 1:
        return num * 100.0

    return num


# ========== 顏色工具：HSL 與漸層填色 ==========

def blend_with_white(rgb, factor=0.15):
    r, g, b = rgb
    r = int(r + (255 - r) * factor)
    g = int(g + (255 - g) * factor)
    b = int(b + (255 - b) * factor)
    return r, g, b


def percentage_to_color(pct):
    if pct is None:
        return None

    pct = max(0.0, min(100.0, pct))

    # 低於等於 0.5%：橘色偏白
    if pct <= 0.5:
        base_rgb = (229, 150, 57)
        r, g, b = blend_with_white(base_rgb, factor=0.15)
        return RGBColor(r, g, b)

    # 高於等於 99.5%：綠色偏白
    if pct >= 99.5:
        h_green, s_green, l_green = 110.0 / 360.0, 0.55, 0.82
        r_f, g_f, b_f = colorsys.hls_to_rgb(h_green, l_green, s_green)
        base_rgb = (
            int(round(r_f * 255)),
            int(round(g_f * 255)),
            int(round(b_f * 255)),
        )
        r, g, b = blend_with_white(base_rgb, factor=0.15)
        return RGBColor(r, g, b)

    # 90% 以下：橘 -> 黃 漸層
    h_orange, l_orange, s_orange = colorsys.rgb_to_hls(229/255.0, 150/255.0, 57/255.0)
    h_yellow, l_yellow, s_yellow = colorsys.rgb_to_hls(255/255.0, 230/255.0, 153/255.0)

    t = min(pct, 90.0) / 90.0

    h = h_orange + (h_yellow - h_orange) * t
    l = l_orange + (l_yellow - l_orange) * t
    s = s_orange + (s_yellow - s_orange) * t

    r_f, g_f, b_f = colorsys.hls_to_rgb(h, l, s)
    base_rgb = (
        int(round(r_f * 255)),
        int(round(g_f * 255)),
        int(round(b_f * 255)),
    )

    if pct >= 90.0:
        r, g, b = blend_with_white(base_rgb, factor=0.30)
    else:
        r, g, b = blend_with_white(base_rgb, factor=0.18)

    return RGBColor(r, g, b)


# ========== 讀取 Excel（支援 Streamlit 上傳檔案） ==========

def load_excel_data(excel_file, sheet_name):
    # Streamlit 上傳的是類似 BytesIO，openpyxl 支援直接讀取
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    if sheet_name not in wb.sheetnames:
        st.error(f"Excel 中找不到工作表：{sheet_name}")
        st.stop()

    ws = wb[sheet_name]
    auto_date_str = extract_latest_date(ws)

    data = {}
    start_row = 4
    end_row = 24

    for r in range(start_row, end_row + 1):
        row_data = {
            "rf": ws.cell(row=r, column=7).value,
            "rs": ws.cell(row=r, column=8).value,
            "lf": ws.cell(row=r, column=11).value,
            "ls": ws.cell(row=r, column=12).value,
            "rf_fat_checks": [ws.cell(row=r, column=c).value for c in range(19, 24)],
            "rs_sat_checks": [ws.cell(row=r, column=c).value for c in range(24, 28)],
            "lf_fat_checks": [ws.cell(row=r, column=c).value for c in range(29, 34)],
            "ls_sat_checks": [ws.cell(row=r, column=c).value for c in range(34, 38)],
        }
        data[r] = row_data

    return data, auto_date_str


# ========== 單一儲存格樣式處理 ==========

def style_cell(cell, value, old_text=None):
    is_na = False
    is_text = False
    pct = None

    if value is None:
        is_na = True
    elif isinstance(value, str):
        v_strip = value.strip()
        if v_strip in NA_TOKENS:
            is_na = True
        else:
            pct = parse_percentage(value)
            if pct is None:
                is_text = True
    else:
        pct = parse_percentage(value)

    # 決定顯示文字
    if is_na:
        if isinstance(value, str) and value.strip() == "-":
            new_text = "-"
        else:
            # 使用真正的 en dash 字元
            new_text = "–"
    elif is_text:
        new_text = str(value).strip()
    else:
        new_text = f"{pct:.0f}%"

    old_norm = (old_text or "").strip()
    new_norm = new_text.strip()
    changed = (not is_na and not is_text and old_norm != "" and old_norm != new_norm)

    cell.text = new_text

    # 填色
    fill = cell.fill
    fill.solid()
    if is_na or is_text:
        fill.fore_color.rgb = RGBColor(200, 200, 200)
    else:
        color = percentage_to_color(pct)
        if color:
            fill.fore_color.rgb = color

    # 文字顏色
    if is_na or is_text:
        font_rgb = RGBColor(80, 80, 80)
    else:
        font_rgb = RGBColor(0, 0, 255) if changed else RGBColor(0, 0, 0)

    tf = cell.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    for para in tf.paragraphs:
        para.alignment = PP_ALIGN.CENTER
        for run in para.runs:
            run.font.name = FONT_NAME
            run.font.size = Pt(TEXT_FONT_SIZE_PT if is_text else FONT_SIZE_PT)
            run.font.color.rgb = font_rgb


# ========== PPT 共用工具 ==========

def force_uniform_grey(cell):
    text = (cell.text or "").strip()
    if text not in DASH_TOKENS:
        return

    cell.text = text
    fill = cell.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(200, 200, 200)

    tf = cell.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for para in tf.paragraphs:
        para.alignment = PP_ALIGN.CENTER
        for run in para.runs:
            run.font.name = FONT_NAME
            run.font.size = Pt(FONT_SIZE_PT)
            run.font.color.rgb = RGBColor(80, 80, 80)


def normalize_all_dash_cells(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            if not getattr(shape, "has_table", False):
                continue
            table = shape.table
            for row in table.rows:
                for cell in row.cells:
                    force_uniform_grey(cell)


def normalize_all_fonts(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                tf = shape.text_frame
                for para in tf.paragraphs:
                    for run in para.runs:
                        run.font.name = FONT_NAME


def find_table_by_size(slide, rows, cols):
    for shape in slide.shapes:
        if getattr(shape, "has_table", False):
            t = shape.table
            if len(t.rows) == rows and len(t.columns) == cols:
                return t
    return None


def find_status_col(table, keyword):
    for c in range(len(table.columns)):
        if keyword in table.cell(0, c).text:
            return c
    return None


# ========== PPT 更新邏輯 ==========

def update_overall_slide0(prs, excel_data):
    slide = prs.slides[0]
    tables = [s.table for s in slide.shapes if getattr(s, "has_table", False)]
    if len(tables) < 2:
        st.warning("Slide 0 找不到預期的第 2 個 table，可能 PPT 模板有變動。")
        return

    table = tables[1]
    for excel_row, d in excel_data.items():
        rf, rs, lf, ls = d["rf"], d["rs"], d["lf"], d["ls"]
        ppt_row_idx = excel_row - 2
        if ppt_row_idx >= len(table.rows):
            continue

        row = table.rows[ppt_row_idx]
        mapping = [
            (5, rf), (6, rs), (9, lf), (10, ls),
        ]
        for col_idx, val in mapping:
            cell = row.cells[col_idx]
            old_text = cell.text
            style_cell(cell, val, old_text)


def update_fat_sat_slides(prs, excel_data):
    # Slide 2: Right-eye FAT
    slide = prs.slides[1]
    table = find_table_by_size(slide, 23, 12)
    if table:
        col_status = find_status_col(table, "FAT Status")
        if col_status is not None:
            for ppt_row_idx in range(2, len(table.rows)):
                excel_row = ppt_row_idx + 2
                if excel_row not in excel_data:
                    continue
                d = excel_data[excel_row]
                rf = d["rf"]
                rf_fat_checks = d["rf_fat_checks"]
                row = table.rows[ppt_row_idx]
                style_cell(row.cells[col_status], rf, row.cells[col_status].text)
                for i, col_idx in enumerate(range(4, 9)):
                    if i >= len(rf_fat_checks):
                        break
                    style_cell(row.cells[col_idx], rf_fat_checks[i], row.cells[col_idx].text)

    # Slide 3: Left-eye FAT
    slide = prs.slides[2]
    table = find_table_by_size(slide, 20, 12)
    if table:
        col_status = find_status_col(table, "FAT Status")
        if col_status is not None:
            for ppt_row_idx in range(2, len(table.rows)):
                excel_row = ppt_row_idx + 2
                if excel_row not in excel_data:
                    continue
                d = excel_data[excel_row]
                lf = d["lf"]
                lf_fat_checks = d["lf_fat_checks"]
                row = table.rows[ppt_row_idx]
                style_cell(row.cells[col_status], lf, row.cells[col_status].text)
                for i, col_idx in enumerate(range(4, 9)):
                    if i >= len(lf_fat_checks):
                        break
                    style_cell(row.cells[col_idx], lf_fat_checks[i], row.cells[col_idx].text)

    # Slide 4: Right-eye SAT
    slide = prs.slides[3]
    table = find_table_by_size(slide, 23, 18)
    if table:
        col_status = find_status_col(table, "SAT Status")
        if col_status is not None:
            for ppt_row_idx in range(2, len(table.rows)):
                excel_row = ppt_row_idx + 2
                if excel_row not in excel_data:
                    continue
                d = excel_data[excel_row]
                rs = d["rs"]
                rs_sat_checks = d["rs_sat_checks"]
                row = table.rows[ppt_row_idx]
                style_cell(row.cells[col_status], rs, row.cells[col_status].text)
                for i, col_idx in enumerate(range(4, 8)):
                    if i >= len(rs_sat_checks):
                        break
                    style_cell(row.cells[col_idx], rs_sat_checks[i], row.cells[col_idx].text)

    # Slide 5: Left-eye SAT
    slide = prs.slides[4]
    table = find_table_by_size(slide, 20, 18)
    if table:
        col_status = find_status_col(table, "SAT Status")
        if col_status is not None:
            for ppt_row_idx in range(2, len(table.rows)):
                excel_row = ppt_row_idx + 2
                if excel_row not in excel_data:
                    continue
                d = excel_data[excel_row]
                ls = d["ls"]
                ls_sat_checks = d["ls_sat_checks"]
                row = table.rows[ppt_row_idx]
                style_cell(row.cells[col_status], ls, row.cells[col_status].text)
                for i, col_idx in enumerate(range(4, 8)):
                    if i >= len(ls_sat_checks):
                        break
                    style_cell(row.cells[col_idx], ls_sat_checks[i], row.cells[col_idx].text)


def update_detail_blocks_for_page3_and_page5(prs, excel_file, sheet_name):
    # 重新讀一次 Excel 保險（Streamlit UploadedFile 可 seek）
    excel_file.seek(0)
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    ws = wb[sheet_name]

    # Slide 3 (index 2)
    slide3 = prs.slides[2]
    table3 = find_table_by_size(slide3, 20, 12)
    if table3:
        for i in range(11):
            excel_row = 14 + i
            ppt_row = 9 + i
            val = ws.cell(row=excel_row, column=11).value
            style_cell(table3.cell(ppt_row, 3), val, table3.cell(ppt_row, 3).text)
            for j, col_excel in enumerate(range(29, 34)):
                val = ws.cell(row=excel_row, column=col_excel).value
                style_cell(table3.cell(ppt_row, 4+j), val, table3.cell(ppt_row, 4+j).text)

    # Slide 5 (index 4)
    slide5 = prs.slides[4]
    table5 = find_table_by_size(slide5, 20, 18)
    if table5:
        for i in range(11):
            excel_row = 14 + i
            ppt_row = 9 + i
            val = ws.cell(row=excel_row, column=12).value
            style_cell(table5.cell(ppt_row, 3), val, table5.cell(ppt_row, 3).text)
            for j, col_excel in enumerate(range(34, 38)):
                val = ws.cell(row=excel_row, column=col_excel).value
                style_cell(table5.cell(ppt_row, 4+j), val, table5.cell(ppt_row, 4+j).text)


def update_cutoff_dates(prs, cutoff_str):
    token = "Last cut-off date"
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                if token in shape.text:
                    shape.text = f"{token} {cutoff_str}"


# ========== Streamlit 主流程 ==========

def main_app():
    st.set_page_config(page_title="自動化 FAT/SAT 報表生成器", layout="wide")

    st.title("🧮 自動化 FAT/SAT 報表生成器")
    st.markdown(
        """
        這個工具會讀取 **Excel** 的最新狀態，自動更新到 **PowerPoint** 報告中：

        1. 上傳來源 Excel (`.xlsx`)
        2. 上傳報告模板 PPT (`.pptx`)
        3. 按下按鈕開始執行更新
        """
    )

    col1, col2 = st.columns(2)

    with col1:
        uploaded_excel = st.file_uploader("📄 上傳 Excel 檔案", type=["xlsx"])
    with col2:
        uploaded_ppt = st.file_uploader("📊 上傳 PowerPoint 模板", type=["pptx"])

    # Cut-off Date 選項
    cutoff_option = st.radio("設定 Cut-off Date", ("自動取得（從 Excel）", "手動輸入"))
    manual_cutoff = ""
    if cutoff_option == "手動輸入":
        manual_cutoff = st.text_input("請輸入日期（例如：2025/11/24）")

    if st.button("🚀 開始執行更新", type="primary"):
        if not uploaded_excel or not uploaded_ppt:
            st.error("請先同時上傳 Excel 和 PPT 檔案！")
            return

        status_area = st.empty()
        progress_bar = st.progress(0)
        logs = []

        def log(msg: str):
            logs.append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            # 只顯示最後 5 行 log
            status_area.code("\n".join(logs[-5:]))

        try:
            log("讀取 Excel 資料中 ...")
            progress_bar.progress(10)
            excel_data, auto_date = load_excel_data(uploaded_excel, SHEET_NAME)

            # 決定 cut-off date
            if cutoff_option == "自動取得（從 Excel）":
                cutoff_str = auto_date
                log(f"自動取得日期：{cutoff_str}")
            else:
                cutoff_str = manual_cutoff
                log(f"使用手動日期：{cutoff_str}")

            if not cutoff_str:
                st.error("Excel 中找不到日期，請改用手動輸入。")
                st.stop()

            progress_bar.progress(30)
            log("讀取 PPT 模板 ...")
            prs = Presentation(uploaded_ppt)

            log("更新 Slide 1 (Overall table)...")
            update_overall_slide0(prs, excel_data)
            progress_bar.progress(50)

            log("更新 FAT/SAT Status 與 Checklists ...")
            update_fat_sat_slides(prs, excel_data)
            progress_bar.progress(70)

            log("更新 Page 3 & 5 詳細 mapping ...")
            update_detail_blocks_for_page3_and_page5(prs, uploaded_excel, SHEET_NAME)

            log("更新 Cut-off dates 並統一 dash / 字型 ...")
            update_cutoff_dates(prs, cutoff_str)
            normalize_all_dash_cells(prs)
            normalize_all_fonts(prs)
            progress_bar.progress(90)

            # 存到記憶體 buffer
            output_buffer = io.BytesIO()
            prs.save(output_buffer)
            output_buffer.seek(0)

            progress_bar.progress(100)
            log("處理完成，可以下載。")
            st.success("✅ 檔案處理完成！")

            today_str = datetime.now().strftime("%Y%m%d")
            out_name = f"Result_{today_str}.pptx"

            st.download_button(
                label="⬇️ 下載更新後的 PPT",
                data=output_buffer,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )

        except Exception as e:
            st.error(f"發生錯誤：{str(e)}")
            import traceback
            st.text(traceback.format_exc())


if __name__ == "__main__":
    main_app()
