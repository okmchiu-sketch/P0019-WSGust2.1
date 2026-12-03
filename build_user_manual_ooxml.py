from __future__ import annotations

import configparser
import html
import json
import os
import struct
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "manual_assets"
OUTPUT = ROOT / "P0019-WSGust2.1_使用者操作手冊.docx"
CONFIG_PATH = ROOT / "config-codis.ini"


def load_rules() -> tuple[list[list[object]], list[list[object]]]:
    config = configparser.ConfigParser()
    if not config.read(CONFIG_PATH, encoding="utf-8"):
        raise FileNotFoundError(CONFIG_PATH)
    payout_rules = json.loads(config.get("RULES", "payout_rules"))
    wind_level_rules = json.loads(config.get("RULES", "wind_level_rules"))
    return payout_rules, wind_level_rules


PAYOUT_RULES, WIND_LEVEL_RULES = load_rules()


def display_number(value: object) -> str:
    if value is None:
        return "null"
    return str(value)


def display_range(lower: object, upper: object, *, strict_open_end: bool = False) -> str:
    if upper is None:
        operator = "大於" if strict_open_end else "以上（含）"
        return f"{operator} {display_number(lower)}"
    return f"{display_number(lower)}–{display_number(upper)}"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def esc(value: object) -> str:
    return html.escape(str(value), quote=True)


def run(text: str, bold: bool = False, italic: bool = False, color: str | None = None,
        size: int | None = None, font: str | None = None) -> str:
    props = []
    if bold:
        props.append("<w:b/>")
    if italic:
        props.append("<w:i/>")
    if color:
        props.append(f'<w:color w:val="{color}"/>')
    if size:
        props.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    if font:
        props.append(f'<w:rFonts w:ascii="{esc(font)}" w:hAnsi="{esc(font)}" w:eastAsia="{esc(font)}"/>')
    rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>'


def paragraph(text: str = "", style: str | None = None, *, bold: bool = False,
              italic: bool = False, color: str | None = None, size: int | None = None,
              align: str | None = None, shading: str | None = None,
              num_id: int | None = None, keep_next: bool = False,
              page_break_before: bool = False, left: int | None = None,
              right: int | None = None, before: int | None = None,
              after: int | None = None, border_color: str | None = None) -> str:
    ppr = []
    # CT_PPr children must follow the WordprocessingML schema sequence.
    if style:
        ppr.append(f'<w:pStyle w:val="{style}"/>')
    if keep_next:
        ppr.append("<w:keepNext/>")
    if page_break_before:
        ppr.append("<w:pageBreakBefore/>")
    if num_id is not None:
        ppr.append(f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>')
    if border_color:
        ppr.append(
            f'<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" '
            f'w:color="{border_color}"/></w:pBdr>'
        )
    if shading:
        ppr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    if any(v is not None for v in (before, after)):
        ppr.append(f'<w:spacing w:before="{before or 0}" w:after="{after or 0}"/>')
    if any(v is not None for v in (left, right)):
        ppr.append(f'<w:ind w:left="{left or 0}" w:right="{right or 0}"/>')
    if align:
        ppr.append(f'<w:jc w:val="{align}"/>')
    ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>" if ppr else ""
    return f"<w:p>{ppr_xml}{run(text, bold, italic, color, size)}</w:p>"


def page_break() -> str:
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def table(headers: list[str], rows: list[list[str]], widths: list[int]) -> str:
    assert sum(widths) == 9360, (widths, sum(widths))
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    border = ''.join(
        f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="B8C2CC"/>'
        for side in ("top", "left", "bottom", "right", "insideH", "insideV")
    )
    props = (
        '<w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblInd w:w="120" w:type="dxa"/>'
        f'<w:tblBorders>{border}</w:tblBorders><w:tblLayout w:type="fixed"/>'
        '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>'
        '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/>'
        '</w:tblCellMar></w:tblPr>'
    )

    def cell(value: str, width: int, header: bool = False) -> str:
        fill = '<w:shd w:val="clear" w:color="auto" w:fill="E8EEF5"/>' if header else ""
        return (
            f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{fill}'
            '<w:vAlign w:val="center"/></w:tcPr>'
            + paragraph(value, "TableText", bold=header, color="17365D" if header else None)
            + '</w:tc>'
        )

    head = '<w:tr><w:trPr><w:tblHeader/></w:trPr>' + "".join(
        cell(value, widths[i], True) for i, value in enumerate(headers)
    ) + '</w:tr>'
    body = "".join(
        '<w:tr>' + "".join(cell(value, widths[i]) for i, value in enumerate(row)) + '</w:tr>'
        for row in rows
    )
    return f'<w:tbl>{props}<w:tblGrid>{grid}</w:tblGrid>{head}{body}</w:tbl>' + paragraph(after=80)


def png_size(path: Path) -> tuple[int, int]:
    with path.open("rb") as f:
        header = f.read(24)
    if header[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError(f"Not PNG: {path}")
    return struct.unpack(">II", header[16:24])


def drawing(rel_id: str, path: Path, doc_pr_id: int, caption: str, width_in: float = 6.25) -> str:
    width_px, height_px = png_size(path)
    cx = int(width_in * 914400)
    cy = int(cx * height_px / width_px)
    name = esc(path.name)
    picture = f'''<w:p><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr><w:r><w:drawing>
<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>
<wp:docPr id="{doc_pr_id}" name="{name}" descr="{esc(caption)}"/>
<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>
<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'''
    return picture + paragraph(caption, "Caption", italic=True, color="5F6B7A", align="center", keep_next=False)


parts: list[str] = []
numbering_instances: list[int] = [1]
next_num_id = 2


def add_heading(text: str, level: int = 1, *, new_page: bool = False) -> None:
    parts.append(paragraph(text, f"Heading{level}", keep_next=True, page_break_before=new_page))


def add_body(text: str) -> None:
    parts.append(paragraph(text, "Normal"))


def add_bullets(items: list[str]) -> None:
    for item in items:
        parts.append(paragraph(item, "Normal", num_id=1, after=80))


def add_numbers(items: list[str]) -> None:
    global next_num_id
    num_id = next_num_id
    next_num_id += 1
    numbering_instances.append(num_id)
    for item in items:
        parts.append(paragraph(item, "Normal", num_id=num_id, after=80))


def add_callout(label: str, text: str, fill: str = "FFF4CE", border: str = "D6B656") -> None:
    parts.append(paragraph(f"{label}　{text}", "Normal", bold=True, shading=fill,
                           border_color=border, left=160, right=160, before=100, after=120))


def add_code(lines: list[str]) -> None:
    for i, line in enumerate(lines):
        parts.append(paragraph(line, "Code", shading="F2F4F7", left=240, right=240,
                               before=60 if i == 0 else 0, after=60 if i == len(lines) - 1 else 0))


# Cover: editorial_cover
parts.extend([paragraph() for _ in range(3)])
parts.append(drawing("rId7", ROOT / "banana_gui.png", 1, "香蕉參數保險系統圖示", 1.05))
parts.append(paragraph("系統操作指南", bold=True, color="2E74B5", size=22, align="center", after=200))
parts.append(paragraph("P0019-WSGust2.1", bold=True, color="17365D", size=54, align="center", after=100))
parts.append(paragraph("香蕉參數保險最大風速資料處理系統", color="1F4D78", size=34, align="center", after=160))
parts.append(paragraph("使用者操作手冊", color="5F6B7A", size=24, align="center", after=900))
parts.append(paragraph("版本日期：2026 年 10 月 30 日", color="5F6B7A", size=20, align="center"))
parts.append(paragraph("適用程式：P0019-WSGust2.1.py（打包執行檔名稱依版本設定）", color="5F6B7A", size=20, align="center"))
parts.append(page_break())

add_heading("文件導覽", 1)
add_bullets([
    "第 1 節：系統用途與完整處理流程",
    "第 2 節：執行前準備與資料夾配置",
    "第 3 節：config-codis.ini 路徑、費率與級數設定",
    "第 4–5 節：保單 Excel 與 CODIS CSV 格式",
    "第 6 節：各操作畫面與逐步說明",
    "第 7–9 節：輸出欄位、費率／級數規則與 Log",
    "第 10–11 節：常見錯誤與執行檢核表",
])
add_callout("閱讀建議", "第一次操作請依第 2 至第 6 節順序執行；日常操作可直接使用附錄 A 快速摘要。", "E8EEF5", "2E74B5")
parts.append(page_break())

add_heading("1. 系統用途與處理流程", 1)
add_body("本系統將保單指定觀測站的 CODIS CSV 風速資料彙整為 Excel，依保單的主測站與備用測站順序取得最大瞬間風，計算風力級數、賠付比例與預估理賠金額，最後回寫保單觀測站 Excel。")
add_callout("快速理解", "操作前準備保單 Excel 與 CODIS CSV；啟動程式後選擇期間，確認缺漏資料，必要時手動調整合併檔，等待進度完成，再檢查自動開啟的保單 Excel。", "E8EEF5", "2E74B5")
add_heading("1.1 完整處理順序", 2)
add_numbers([
    "讀取 config-codis.ini，確認 CODIS、輸出目錄、保單檔及合併檔位置。",
    "讀取保單中的主測站及備用測站代號，檢查所選日期是否缺少 CODIS CSV。",
    "依日期、觀測站與檔名規則篩選 CSV，產生 OUTPUT\\merged_WSGust.xlsx。",
    "若選擇手動調整，開啟合併檔供使用者修正，再由程式自動儲存及關閉 Excel。",
    "逐筆處理保單並顯示總筆數、目前筆數、百分比與進度條。",
    "回寫保單 Excel 的 I 至 O 欄，開啟結果檔並顯示 5 秒完成訊息。",
])
add_heading("1.2 建議資料夾配置", 2)
add_code([
    "P0019-WSGust2.1\\",
    "├─ P0019-WSGust2.1.py 或打包後的執行檔",
    "├─ config-codis.ini",
    "├─ 香蕉參數險_保單觀測站資訊.xlsx",
    "├─ banana_gui.png",
    "├─ CODIS\\            （原始觀測站 CSV）",
    "├─ OUTPUT\\           （merged_WSGust.xlsx）",
    "└─ LOG\\              （執行與缺漏紀錄）",
])

add_heading("2. 執行前準備", 1, new_page=True)
add_heading("2.1 系統與檔案需求", 2)
add_bullets([
    "Windows 電腦；執行檔為單一 EXE，不需另外安裝 Python。",
    "Microsoft Excel：若使用手動調整及結果自動開啟功能，電腦需可正常開啟 .xlsx。",
    "config-codis.ini 必須可被程式讀取；建議與 EXE 放在同一資料夾。",
    "保單觀測站 Excel 必須存在，且欄名符合第 4 節。",
    "CODIS CSV 檔名、日期與測站代號必須符合第 5 節。",
])
add_callout("重要", "執行前請先關閉 OUTPUT\\merged_WSGust.xlsx 與保單觀測站 Excel，以免程式無法刪除舊檔或回寫結果。", "FDE7E9", "C00000")
add_heading("2.2 操作前檢查", 2)
add_bullets([
    "確認要查詢的開始與結束日期時間。",
    "確認保單測站代號與 CODIS 檔名大小寫及內容一致。",
    "確認 OUTPUT 與 LOG 資料夾可寫入。",
    "若要手動調整，先保存其他正在編輯的 Excel 活頁簿。",
])

add_heading("3. 設定檔 config-codis.ini", 1, new_page=True)
add_callout("檔名確認", "程式實際讀取 config-codis.ini。請勿改名為 config.ini、config.ins 或 config-codis.ini.txt；設定檔應與 EXE 放在同一資料夾。")
add_callout("費率來源", "賠付比例與風險級數不寫在 EXE 內。程式每次執行保單計算時，都會重新讀取 config-codis.ini 的 [RULES]。", "E8EEF5", "2E74B5")
add_heading("3.1 完整設定範例", 2)
add_code(CONFIG_PATH.read_text(encoding="utf-8").splitlines())
add_heading("3.2 路徑參數逐項說明", 2)
parts.append(table(["參數", "必要", "用途", "範例與注意事項"], [
    ["codis_directory", "是", "CODIS 原始 CSV 所在目錄。", "CODIS；相對路徑以設定檔所在資料夾為基準，也可填絕對路徑。"],
    ["output_directory", "是", "存放合併後風速 Excel。", "OUTPUT；不存在時程式會自動建立。"],
    ["policy_file", "是", "保單資料及計算結果回寫檔。", "香蕉參數險_保單觀測站資訊.xlsx；執行時不可被 Excel 鎖定。"],
    ["wind_data_file", "是", "合併後風速檔名或完整路徑。", "merged_WSGust.xlsx；相對檔名會放在 output_directory。"],
], [2100, 1000, 2600, 3660]))
add_heading("3.3 費率與級數參數格式", 2)
parts.append(table(["參數", "每筆格式", "第三個值", "用途"], [
    ["payout_rules", "[風速下限, 風速上限, 賠付比例]", "賠付比例數值", "依最大風速決定 L 欄賠付比例。"],
    ["wind_level_rules", "[級數, 風速下限, 風速上限]", "風速上限", "依最大風速決定 K 欄風險級數。"],
], [1900, 3300, 1700, 2460]))
add_bullets([
    "賠付比例請填數字，例如 50 代表 50%；不可填 50%、\"50\" 或中文文字。",
    "風險級數必須是整數；風速上下限及賠付比例必須是有效數字。",
    "每筆規則必須剛好有三個值，並以半形中括號 [ ] 與半形逗號 , 分隔。",
    "無上限時填小寫 null，不能加引號；null 只能放在最後一筆規則的上限。",
    "規則必須依風速由小到大排列，前後區間不可重疊；兩組規則都至少保留一筆。",
])
add_heading("3.4 修改費率／級數的標準步驟", 2)
add_numbers([
    "先複製 config-codis.ini 作為備份，例如 config-codis_修改前.ini。",
    "確認 P0019-WSGust 程式未在執行，再以記事本或文字編輯器開啟設定檔。",
    "只修改 [RULES] 下方的數字；若調整風速區間，應同步檢查 payout_rules 與 wind_level_rules。",
    "確認中括號、逗號及 null 均為半形格式，並以 UTF-8 儲存。",
    "重新啟動程式；新規則會套用於本次保單計算，不需要重新製作 EXE。",
    "完成後抽查保單 K 欄級數、L 欄賠付比例及 M 欄預估理賠金額。",
])
add_callout("重要邊界", "目前計算邏輯中，payout_rules 的無上限規則包含下限；wind_level_rules 的無上限規則則必須大於下限。因此現行 61.3 m/s 的賠付比例為 50，但級數寫入 0；大於 61.3 m/s 才是第 18 級。", "FDE7E9", "C00000")
add_heading("3.5 相對與絕對路徑", 2)
add_bullets([
    "相對路徑：例如 CODIS、OUTPUT，會從 config-codis.ini 所在資料夾開始尋找。",
    "絕對路徑：例如 D:\\P0019_Data\\CODIS，可將資料放在其他磁碟。",
    "路徑含中文或空白可直接填寫，不需加引號。設定檔請以 UTF-8 儲存。",
])

add_heading("4. 保單觀測站 Excel 格式", 1, new_page=True)
add_body("程式以第一列欄名辨識資料。下列五個欄位為必要欄位，欄名必須完全一致。測站名稱欄可以保留，但不參與程式比對。")
parts.append(table(["必要欄位", "內容", "範例", "規則"], [
    ["保單號碼", "保單唯一識別碼", "0426EBW0000001", "空白時個別 Log 檔名以 NA 替代。"],
    ["主測站代號", "第一順位測站", "C0F0B0", "每個時間點先取主測站有效值。"],
    ["備用測站1代號", "第二順位測站", "K2F750", "主站為空白或 X 時依序取用。"],
    ["備用測站2代號", "第三順位測站", "C0F850", "可空白；前兩站無有效值時取用。"],
    ["保額", "預估理賠計算基礎", "73925", "可含逗號；無法轉為數字時預估理賠金額為 0。"],
], [1900, 2600, 2000, 2860]))
add_callout("比對規則", "每一時間點依「主測站 → 備用測站 1 → 備用測站 2」順序，取第一個不是空白、不是 X 的 WSGust 值；再從整段期間找最大值。", "E8EEF5", "2E74B5")

add_heading("5. CODIS CSV 格式與命名", 1, new_page=True)
add_heading("5.1 檔名規則", 2)
add_code(["觀測站代號-YYYY-MM-DD.csv", "例如：C0F0B0-2026-07-11.csv"])
add_bullets([
    "檔名必須包含有效日期 YYYY-MM-DD，日期前方文字會視為觀測站代號。",
    "程式只處理保單 Excel 中出現的觀測站代號。",
    "檔名含「複製」或 (1) 至 (9) 的備份檔會自動略過。",
    "支援 UTF-8；讀取失敗時會再嘗試 Big5。",
    "執行前會檢查預期日期的 CSV 是否存在，並讀取標題列確認有風速欄位。",
])
add_heading("5.2 CSV 欄位規則", 2)
parts.append(table(["項目", "規則", "可接受範例"], [
    ["時間欄", "第一欄，內容需可轉為 0 至 24 的小時。", "0、01、12、24"],
    ["風速欄", "標題列須有「最大瞬間風(m/s)」或相容欄名「最大瞬間風」、「WSGust」。", "最大瞬間風(m/s)、WSGust"],
    ["風速值", "數值參與最大值計算；X 或空白視為無效。", "8.5、20.6、X、空白"],
    ["24 時", "來源日期 24 時等同隔日 00 時。", "2026-07-11-24"],
], [2000, 4500, 2860]))

add_heading("6. 畫面操作與完整步驟", 1, new_page=True)
add_heading("6.1 啟動畫面：日期時間與手動調整", 2)
parts.append(drawing("rId8", ASSETS / "screen_01_main.png", 2, "圖 1 啟動畫面示意"))
parts.append(table(["畫面項目", "操作方式"], [
    ["開始時間", "依序選擇年、月、日、時；小時可選 01 至 24。"],
    ["結束時間", "必須等於或晚於開始時間。"],
    ["手動調整－否", "直接使用程式產生的 merged_WSGust.xlsx 計算。"],
    ["手動調整－是", "合併後開啟 merged_WSGust.xlsx，等待使用者修正。"],
    ["開始執行", "開始檢查 CODIS 完整性及後續處理。"],
    ["取消／Esc", "不執行並結束程式。"],
], [2900, 6460]))
add_callout("日期提醒", "畫面上的 24 時代表該來源日期結束時刻，例如 2026-07-11-24 等同 2026-07-12-00。")

add_heading("6.2 CODIS 缺漏提示", 2, new_page=True)
parts.append(drawing("rId9", ASSETS / "screen_02_missing.png", 3, "圖 2 CODIS 資料缺漏提示示意"))
add_bullets([
    "檢查項目包含 CSV 檔案是否存在、標題列是否有最大瞬間風欄位，以及標題列能否讀取。",
    "按「是」：忽略缺漏並繼續；缺漏原因會記錄於 LOG，相關保單 O 欄標示「測站代號-無CODIS資料」。",
    "按「否」：立即停止，不執行合併與保單回寫。",
    "畫面最多預覽 15 筆；其餘缺漏請開啟訊息中所列 LOG 檔查看。",
])

add_heading("6.3 手動調整 merged_WSGust.xlsx", 2, new_page=True)
parts.append(drawing("rId10", ASSETS / "screen_03_manual.png", 4, "圖 3 手動調整提醒示意"))
add_numbers([
    "在 Excel 中檢查或修正各測站風速；A 欄為時間，B 欄起為測站代號。",
    "完成後請勿手動關閉 EXCEL，也不要另存為其他檔名。",
    "回到提醒視窗按「確定」，由程式自動儲存並關閉 Excel，再繼續保單計算。",
    "若不繼續，按「取消」中止後續處理。",
])
add_callout("高風險提醒", "按「確定」後會儲存並關閉目前 Excel 應用程式中的所有活頁簿。請先保存其他工作；若有尚未命名的活頁簿，程式會取消自動關閉並顯示錯誤。", "FDE7E9", "C00000")

add_heading("6.4 保單處理進度", 2, new_page=True)
parts.append(drawing("rId11", ASSETS / "screen_04_progress.png", 5, "圖 4 保單處理進度示意"))
add_bullets([
    "「處理共 X 筆」為保單 Excel 的資料列數。",
    "「目前處理第 Y 筆」會在每張保單開始計算時更新。",
    "完成度以百分比顯示至小數 1 位，並與進度條同步。",
    "視窗會在處理完成或發生錯誤時自動關閉，使用者不需手動關閉。",
])
add_heading("6.5 執行完成", 2)
add_bullets([
    "程式自動開啟保單觀測站 Excel。",
    "完成訊息列出日期時間範圍與結果檔位置，5 秒後自動關閉。",
    "請檢查 I 至 O 欄，並依公司作業規範保存或另存結果。",
])

add_heading("7. 輸出檔案說明", 1, new_page=True)
add_heading("7.1 合併風速檔 merged_WSGust.xlsx", 2)
parts.append(table(["欄位", "內容"], [
    ["A 欄：時間", "格式 YYYY-MM-DD-HH，依時間由新到舊排列。"],
    ["B 欄起：觀測站", "每欄為一個測站代號，儲存該時間的 WSGust。"],
    ["空白或 X", "保單計算時視為無效值，會依序改取備用測站。"],
], [3000, 6360]))
add_heading("7.2 保單 Excel 回寫欄位", 2)
add_callout("覆寫範圍", "每次執行會先清空第 2 列以下 I 至 O 欄舊資料，再寫入本次結果；其他欄位不在此清除範圍。")
parts.append(table(["欄位", "欄名", "內容與格式"], [
    ["I", "日期時間", "最大風速發生時間，例如 2026-07-11-08。"],
    ["J", "最大風速", "測站代號-最大風速，例如 C0F0B0-20.6。"],
    ["K", "級數", "依風速區間換算；無有效風速時寫入 0。"],
    ["L", "賠付比例", "數值，例如 2、5、10、20、25、40、50。"],
    ["M", "預估理賠金額", "保額 × 賠付比例 ÷ 100；保額無效時為 0。"],
    ["N", "處理日期時間", "回寫時間，格式 YYYY-MM-DD HH:MM:SS。"],
    ["O", "備註", "缺漏時寫「測站代號-無CODIS資料」；多站以「、」分隔。"],
], [900, 1900, 6560]))

add_heading("8. 費率、級數與理賠計算", 1, new_page=True)
add_body("以下內容由本手冊產生時的 config-codis.ini 讀取，供使用者核對現行設定。若之後修改設定檔，請以實際 config-codis.ini 為準。")
add_heading("8.1 現行賠付比例規則", 2)
parts.append(table(["最大風速範圍（m/s）", "賠付比例設定值", "Excel L 欄"], [
    [display_range(lower, upper), display_number(ratio), f"{display_number(ratio)}%"]
    for lower, upper, ratio in PAYOUT_RULES
], [4300, 2500, 2560]))
add_heading("8.2 現行風險級數規則", 2)
parts.append(table(["級數", "最大風速範圍（m/s）", "Excel K 欄"], [
    [display_number(level), display_range(lower, upper, strict_open_end=upper is None), display_number(level)]
    for level, lower, upper in WIND_LEVEL_RULES
], [1800, 4860, 2700]))
add_heading("8.3 預估理賠金額", 2)
add_body("M 欄預估理賠金額 = 保額 × L 欄賠付比例 ÷ 100。例如保額 1,000,000 元、賠付比例 25，預估理賠金額為 250,000 元。")
add_callout("未符合規則", "最大風速未落入任何 payout_rules 區間、無有效風速或數值無法解析時，賠付比例為 0。未落入 wind_level_rules 時，Excel K 欄寫入數字 0。", "E8EEF5", "2E74B5")
add_callout("區間空隙", "例如 17.1 與 17.2 之間若出現更多小數位的風速，將不符合任一現行區間。調整規則時請確認是否要保留此類空隙。", "FFF4CE", "D6B656")

add_heading("9. LOG 與稽核資料", 1, new_page=True)
parts.append(table(["檔案", "產生時機", "內容"], [
    ["P0019-WSGust_YYYYMMDD_HHMMSS.log", "每次執行", "設定路徑、篩選檔案、讀取結果、錯誤與完成摘要。"],
    ["CODIS缺漏觀測站_YYYYMMDD_HHMMSS.log", "發現缺檔、CSV 標題欄位缺漏或標題列讀取失敗", "測站代號、日期、缺漏原因及檢查範圍。"],
    ["保單號碼-WSGust-YYYY-MM-DD-HH-MM.txt", "逐筆保單計算", "逐時使用測站、WSGust、最大值、級數、賠付比例與預估理賠。"],
], [3350, 2200, 3810]))
add_bullets([
    "發生錯誤時，先查看時間最新的主 Log，再依保單號碼查看個別 TXT。",
    "LOG 建議依公司資料保存政策定期備份或清理。",
])

add_heading("10. 常見錯誤與處理方式", 1, new_page=True)
parts.append(table(["畫面／錯誤訊息", "原因", "建議處理"], [
    ["找不到 config-codis.ini", "檔名、位置或副檔名不正確。", "確認與 EXE 同層；避免成為 .ini.txt。"],
    ["缺少 [RULES]／payout_rules／wind_level_rules", "費率設定區段或必要參數被刪除。", "依第 3 節補回完整名稱與陣列。"],
    ["不是有效的 JSON 陣列", "括號、逗號、引號或 null 格式錯誤。", "對照第 3.1 節；使用半形符號及小寫 null。"],
    ["區間重疊或順序錯誤", "規則未依風速遞增，或本筆下限小於等於前筆上限。", "重新排序並調整上下限，避免重疊。"],
    ["null 上限只能出現在最後一筆", "非最後一筆已設定為無上限。", "只在最後一筆規則的上限使用 null。"],
    ["找不到 policy_file", "設定路徑錯誤或檔案不存在。", "核對 policy_file；相對路徑以設定檔位置為基準。"],
    ["policy_file 缺少欄位", "必要欄名被改名、刪除或多出空白。", "依第 4 節恢復五個必要欄名。"],
    ["日期範圍內沒有符合條件的 CSV", "期間、檔名或測站代號不符合。", "核對日期、檔名與保單測站，並檢查備份檔排除規則。"],
    ["CODIS 缺漏提示：標題列缺少「最大瞬間風(m/s)」欄位", "CSV 標題列沒有「最大瞬間風(m/s)」、「最大瞬間風」或 WSGust 欄名。", "檢查 CSV 欄名及編碼；修正後重新執行。若選擇繼續，該測站資料可能不完整。"],
    ["無法找到 WSGust 列", "讀取資料時無法辨識風速欄。", "確認 CSV 標題列及欄位格式後重新執行。"],
    ["無法移除舊合併檔", "merged_WSGust.xlsx 正被開啟。", "關閉該檔及 Excel 後重試。"],
    ["無法儲存保單檔", "保單 Excel 被鎖定或無寫入權限。", "關閉保單 Excel，確認權限後重試。"],
    ["發現尚未命名的 Excel 活頁簿", "手動調整時有未儲存的新活頁簿。", "先另存或關閉該活頁簿，再重新操作。"],
    ["Failed to remove temporary directory: _MEI…", "單檔 EXE 結束時暫存目錄被短暫占用。", "通常不影響結果；先關閉 Excel。若持續發生，重新開機並請資訊人員檢查防毒政策。"],
], [3050, 2600, 3710]))

add_heading("11. 每次執行檢核表", 1, new_page=True)
add_heading("11.1 執行前", 2)
add_bullets([
    "□ 確認 config-codis.ini 的四個路徑參數及兩組 [RULES]。",
    "□ 修改費率後，確認數字、括號、逗號、null、順序與區間皆正確。",
    "□ 確認保單 Excel 必要欄位與保額。",
    "□ 確認 CODIS CSV 檔名、日期、測站代號及 WSGust 欄。",
    "□ 關閉舊的 merged_WSGust.xlsx 與保單結果檔。",
    "□ 若可能手動調整，先保存其他 Excel 工作。",
])
add_heading("11.2 執行後", 2)
add_bullets([
    "□ 確認完成訊息的日期時間範圍。",
    "□ 抽查 J 欄是否為「測站代號-最大風速」。",
    "□ 檢查 K 至 M 欄級數、比例與預估理賠。",
    "□ 檢查 O 欄 CODIS 缺漏備註。",
    "□ 如有警告，保存 LOG 並依第 10 節處理。",
])

add_heading("附錄 A：快速操作摘要", 1, new_page=True)
parts.append(table(["步驟", "操作", "確認重點"], [
    ["1", "執行 P0019-WSGust 程式。", "設定檔與資料位置正確。"],
    ["2", "選擇日期時間及是否手動調整。", "開始時間不可晚於結束時間。"],
    ["3", "遇到 CODIS 缺漏提示時決定是否繼續。", "繼續者須檢查 O 欄及缺漏 Log。"],
    ["4", "修改 Excel 後保持開啟，再按「確定」。", "勿手動關閉 Excel。"],
    ["5", "等待進度達 100%。", "畫面顯示總筆數、目前筆數及百分比。"],
    ["6", "檢查自動開啟的保單 Excel。", "核對 I 至 O 欄與 Log。"],
], [1100, 4700, 3560]))
add_callout("完成", "操作完畢後，請依公司資料保存與稽核規範保存結果 Excel 及相關 Log。", "E8EEF5", "2E74B5")

sect_pr = '''<w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:footerReference w:type="default" r:id="rId6"/>
<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
<w:cols w:space="708"/><w:docGrid w:linePitch="312"/></w:sectPr>'''
document_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body>{''.join(parts)}{sect_pr}</w:body></w:document>'''

styles_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Microsoft JhengHei" w:hAnsi="Microsoft JhengHei" w:eastAsia="Microsoft JhengHei"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Microsoft JhengHei" w:hAnsi="Microsoft JhengHei" w:eastAsia="Microsoft JhengHei"/><w:color w:val="1F2937"/><w:sz w:val="21"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="200"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2E74B5"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="140"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="2E74B5"/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:color w:val="1F4D78"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TableText"><w:name w:val="Table Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="40" w:line="260" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="260" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft JhengHei"/><w:sz w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="Caption"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="80" w:after="120"/></w:pPr><w:rPr><w:i/><w:color w:val="5F6B7A"/><w:sz w:val="18"/></w:rPr></w:style>
</w:styles>'''

nums = ['<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>']
for num_id in numbering_instances:
    if num_id != 1:
        nums.append(f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>')
numbering_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="{W_NS}">
<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="540"/></w:tabs><w:ind w:left="540" w:hanging="270"/></w:pPr><w:rPr><w:rFonts w:ascii="Microsoft JhengHei" w:eastAsia="Microsoft JhengHei"/></w:rPr></w:lvl></w:abstractNum>
<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="540"/></w:tabs><w:ind w:left="540" w:hanging="270"/></w:pPr></w:lvl></w:abstractNum>
{''.join(nums)}</w:numbering>'''

header_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="{W_NS}"><w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="D7DBE2"/></w:pBdr></w:pPr>{run('P0019-WSGust2.1 使用者操作手冊', color='5F6B7A', size=17)}</w:p></w:hdr>'''
footer_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="{W_NS}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr>{run('富邦產險－香蕉參數保險　｜　第 ', color='5F6B7A', size=17)}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>{run(' 頁／共 ', color='5F6B7A', size=17)}<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple>{run(' 頁', color='5F6B7A', size=17)}</w:p></w:ftr>'''

rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/banana_gui.png"/>
<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/screen_01_main.png"/>
<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/screen_02_missing.png"/>
<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/screen_03_manual.png"/>
<Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/screen_04_progress.png"/>
</Relationships>'''

content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''

package_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

core_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>P0019-WSGust2.1 使用者操作手冊</dc:title><dc:subject>香蕉參數保險最大風速資料處理系統</dc:subject><dc:creator>富邦產險</dc:creator><cp:lastModifiedBy>富邦產險</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-10-30T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-10-30T00:00:00Z</dcterms:modified></cp:coreProperties>'''
app_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><Company>富邦產險</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>'''
settings_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="{W_NS}"><w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'''

images = {
    "word/media/banana_gui.png": ROOT / "banana_gui.png",
    "word/media/screen_01_main.png": ASSETS / "screen_01_main.png",
    "word/media/screen_02_missing.png": ASSETS / "screen_02_missing.png",
    "word/media/screen_03_manual.png": ASSETS / "screen_03_manual.png",
    "word/media/screen_04_progress.png": ASSETS / "screen_04_progress.png",
}
for path in images.values():
    if not path.exists():
        raise FileNotFoundError(path)

with zipfile.ZipFile(OUTPUT, "w", zipfile.ZIP_DEFLATED) as zf:
    zf.writestr("[Content_Types].xml", content_types)
    zf.writestr("_rels/.rels", package_rels)
    zf.writestr("docProps/core.xml", core_xml)
    zf.writestr("docProps/app.xml", app_xml)
    zf.writestr("word/document.xml", document_xml)
    zf.writestr("word/styles.xml", styles_xml)
    zf.writestr("word/numbering.xml", numbering_xml)
    zf.writestr("word/settings.xml", settings_xml)
    zf.writestr("word/header1.xml", header_xml)
    zf.writestr("word/footer1.xml", footer_xml)
    zf.writestr("word/_rels/document.xml.rels", rels_xml)
    for archive_name, file_path in images.items():
        zf.write(file_path, archive_name)

print(OUTPUT)
