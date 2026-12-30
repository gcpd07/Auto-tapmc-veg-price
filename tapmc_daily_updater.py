import os
import time
import datetime
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

EXCEL_PATH = "蔬菜品項清單_北農拍賣均價.xlsx"
TARGET_URL = "https://www.tapmc.com.tw/tapmc10/EU_search.aspx?Q=1"

LINE_CHANNEL_ACCESS_TOKEN = "".join(
    (os.environ.get("LINE_CHANNEL_ACCESS_TOKEN") or "").split()
)
EXCEL_DOWNLOAD_URL = os.environ.get(
    "EXCEL_DOWNLOAD_URL",
    "https://raw.githubusercontent.com/gcpd07/Auto-tapmc-veg-price/main/蔬菜品項清單_北農拍賣均價.xlsx",
)


def fetch_tapmc_veg_prices(target_date: datetime.date, max_retries: int = 4) -> dict:
    """向北農網站查詢當日蔬菜拍賣均價（含自動重試機制），休市或無資料回傳空 dict"""
    roc_year = str(target_date.year - 1911)
    month = f"{target_date.month:02d}"
    day = f"{target_date.day:02d}"

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }

    last_error = None
    for attempt in range(1, max_retries + 1):
        try:
            session = requests.Session()
            print(f"第 {attempt}/{max_retries} 次連線北農網站...")
            resp_get = session.get(TARGET_URL, headers=headers, timeout=45)
            resp_get.raise_for_status()
            soup = BeautifulSoup(resp_get.text, "html.parser")

            def get_val(name):
                el = soup.find("input", {"name": name})
                return el["value"] if el and el.has_attr("value") else ""

            payload = {
                "__VIEWSTATE": get_val("__VIEWSTATE"),
                "__VIEWSTATEGENERATOR": get_val("__VIEWSTATEGENERATOR"),
                "__EVENTVALIDATION": get_val("__EVENTVALIDATION"),
                "ddl_year_s": roc_year,
                "ddl_mon_s": month,
                "ddl_day_s": day,
                "ddl_year_e": roc_year,
                "ddl_mon_e": month,
                "ddl_day_e": day,
                "ddl_goods_code": "V",   # 蔬菜
                "ddl_market": "%",       # 全部市場
                "ddl_unit": "%",         # 全部運銷單位
                "txt_supply_no": "",     # 供應代號空白
                "txt_goods_no": "",      # 品名代號空白
                "btn_submit": "查詢",
            }

            resp_post = session.post(TARGET_URL, data=payload, headers=headers, timeout=45)
            resp_post.raise_for_status()
            soup_res = BeautifulSoup(resp_post.text, "html.parser")

            prices = {}
            target_table = None
            for table in soup_res.find_all("table"):
                text = table.get_text()
                if "品名代號" in text and "平均價" in text:
                    target_table = table
                    break

            if not target_table:
                print("找不到查詢結果表格，可能當日休市或無資料。")
                return prices

            for tr in target_table.find_all("tr")[1:]:
                tds = [td.get_text(strip=True) for td in tr.find_all("td")]
                if len(tds) >= 4:
                    code = tds[0].strip()
                    avg_price_str = tds[3].replace(",", "").strip()
                    try:
                        prices[code] = float(avg_price_str)
                    except ValueError:
                        continue

            return prices

        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_error = e
            print(f"連線逾時或失敗（第 {attempt} 次）：{e}")
            if attempt < max_retries:
                wait_sec = attempt * 10
                print(f"等待 {wait_sec} 秒後重試...")
                time.sleep(wait_sec)

    raise RuntimeError(f"連續 {max_retries} 次連線北農網站皆失敗：{last_error}")


def update_excel(target_date: datetime.date, price_map: dict) -> int:
    """將當日均價填入第一分頁右側新欄位（自動套用配色樣式），並動態更新第二分頁折線圖"""
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws1 = wb["蔬菜品項及價格"]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=12, bold=True, color="FFFFFF")
    date_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    date_font = Font(name="微軟正黑體", size=12, bold=True, color="000000")
    data_font = Font(name="微軟正黑體", size=12, color="000000")
    center_align = Alignment(horizontal="center", vertical="center")

    date_str = target_date.strftime("%Y-%m-%d")
    target_col = None
    col = 9
    while ws1.cell(2, col).value is not None:
        cell_val = ws1.cell(2, col).value
        cell_date_str = (
            cell_val.strftime("%Y-%m-%d")
            if isinstance(cell_val, datetime.datetime)
            else str(cell_val)[:10]
        )
        if cell_date_str == date_str:
            target_col = col
            break
        col += 1

    if target_col is None:
        target_col = col
        h_cell = ws1.cell(1, target_col)
        if not isinstance(h_cell, MergedCell):
            if h_cell.value is None and target_col == 9:
                h_cell.value = "北農拍賣均價"
            h_cell.fill = header_fill
            h_cell.font = header_font
            h_cell.alignment = center_align

        d_cell = ws1.cell(2, target_col, value=target_date)
        d_cell.number_format = "mm/dd"
        d_cell.font = date_font
        d_cell.fill = date_fill
        d_cell.alignment = center_align
    else:
        d_cell = ws1.cell(2, target_col)
        d_cell.number_format = "mm/dd"
        d_cell.font = date_font
        d_cell.fill = date_fill
        d_cell.alignment = center_align

    for c_idx in range(9, target_col + 1):
        hc = ws1.cell(1, c_idx)
        if not isinstance(hc, MergedCell):
            hc.fill = header_fill
            hc.font = header_font
            hc.alignment = center_align

    updated_count = 0
    max_r = ws1.max_row
    for r in range(3, max_r + 1):
        code = ws1.cell(r, 4).value
        if code and str(code).strip() in price_map:
            cell = ws1.cell(r, target_col, value=price_map[str(code).strip()])
            cell.font = data_font
            cell.alignment = Alignment(horizontal="right", vertical="center")
            updated_count += 1

    date_cols = []
    c = 9
    while ws1.cell(2, c).value is not None:
        date_cols.append(c)
        c += 1

    ws2 = wb["價格走勢圖"]
    for r in range(8, ws2.max_row + 1):
        ws2.cell(r, 1).value = None
        ws2.cell(r, 2).value = None

    for idx, c_idx in enumerate(date_cols):
        row_idx = 8 + idx
        col_letter = get_column_letter(c_idx)
        ws2[f"A{row_idx}"] = f"='蔬菜品項及價格'!{col_letter}$2"
        ws2[f"A{row_idx}"].number_format = "yyyy-mm-dd"
        ws2[f"B{row_idx}"] = (
            f"=IFERROR(INDEX('蔬菜品項及價格'!{col_letter}$3:{col_letter}${max_r}, "
            f"MATCH($B$3, $M$2:$M${max_r - 1}, 0)), NA())"
        )

    last_data_row = 7 + len(date_cols)

    ws2._charts.clear()
    chart = LineChart()
    chart.title = None
    chart.legend = None
    chart.varyColors = False
    chart.y_axis.title = "平均價 (元/公斤)"
    chart.x_axis.title = None
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    chart.width = 22
    chart.height = 12

    data = Reference(ws2, min_col=2, min_row=7, max_row=last_data_row)
    cats = Reference(ws2, min_col=1, min_row=8, max_row=last_data_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    series = chart.series[0]
    series.graphicalProperties.line.solidFill = "1F77B4"
    series.graphicalProperties.line.width = 28000
    series.marker.symbol = "circle"
    series.marker.size = 6
    series.marker.graphicalProperties.solidFill = "1F77B4"
    series.marker.graphicalProperties.line.solidFill = "1F77B4"

    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    series.dLbls.showLegendKey = False

    ws2.add_chart(chart, "D3")

    wb.save(EXCEL_PATH)
    return updated_count


def push_to_all_followers(message_text: str):
    """透過 LINE Messaging API Broadcast 群發給所有官方帳號好友"""
    if not LINE_CHANNEL_ACCESS_TOKEN:
        print("未設定 LINE_CHANNEL_ACCESS_TOKEN，跳過推播。")
        return

    url = "https://api.line.me/v2/bot/message/broadcast"
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {LINE_CHANNEL_ACCESS_TOKEN}",
    }
    body = {
        "messages": [{"type": "text", "text": message_text}],
    }
    resp = requests.post(url, headers=headers, json=body, timeout=15)
    resp.raise_for_status()
    print("LINE 官方帳號群發成功！")


def main():
    tw_now = datetime.datetime.utcnow() + datetime.timedelta(hours=8)
    today = tw_now.date()
    print(f"開始執行北農行情查詢：{today}")

    price_map = fetch_tapmc_veg_prices(today)
    if not price_map:
        print("當日無拍賣資料（可能為休市日），發送無資料通知。")
        msg = (
            f"【北農拍賣均價每日更新】{today}\n"
            f"今日無拍賣均價。"
        )
        push_to_all_followers(msg)
        return

    updated_count = update_excel(today, price_map)
    print(f"已更新 Excel：{updated_count} 筆品項")

    msg = (
        f"【北農拍賣均價每日更新】{today}\n"
        f"已自動更新 {updated_count} 項蔬菜均價與「價格走勢圖」分頁。\n\n"
        f"📥 下載最新 Excel：\n{EXCEL_DOWNLOAD_URL}"
    )
    push_to_all_followers(msg)


if __name__ == "__main__":
    main()
