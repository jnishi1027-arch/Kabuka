import time
import pandas as pd
import yfinance as yf
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import ChartLines

companies = {
    "7203.T": "トヨタ自動車",
    "6758.T": "ソニーグループ",
    "8306.T": "三菱UFGフィナンシャルG",
    "9984.T": "ソフトバンクグループ",
    "6861.T": "キーエンス",
    
}
summary_list =[]
history_dict ={}

def add_stock_chart(worksheet, company_name, max_row):
    chart = LineChart()
    chart.title = f"{company_name} 株価推移(終値)"
    chart.style = 10
    chart.legend = None
    chart.width = 20
    chart.height = 11
    
    chart.y_axis.title = "株価(円)"
    chart.y_axis.delete = False
    chart.y_axis.majorGridlines = ChartLines()
    chart.y_axis.majorTickMark = "out"
    chart.y_axis.number_format = "#, ##0"
    
    chart.x_axis.title = "日付"
    chart.x_axis.delete = False
    chart.x_axis.majorTickMark = "out"
    chart.x_axis.tickLblSkip = 15
    
    data = Reference(worksheet, min_col=5, min_row=1, max_row=max_row)
    dates = Reference(worksheet, min_col=1, min_row=2, max_row=max_row)
    
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(dates)
    
    line = chart.series[0].graphicalProperties.line
    line.solidFill = "1F4E78"
    line.width = 25000
    
    worksheet.add_chart(chart, "H2")

def custom_round(value, digit=0):
    if value is None:
        return None
    d_val = Decimal(str(value))
    if digit > 0:
        target = "0." + "0" * (digit -1) + "1"
    elif digit ==0:
        target ="1"
    else:
        target = f"1E+{abs(digit)}"
    rounded = d_val.quantize(Decimal(target), rounding=ROUND_HALF_UP)
    return int(rounded) if digit <= 0 else float(rounded)

print("データ取得を開始します...")

for ticker, jp_name in companies.items():
    print(f"取得中: {jp_name} ({ticker})")
    stock = yf.Ticker(ticker)
    info = stock.info
    market_cap = info.get("marketCap")
    market_cap_oku = (market_cap / 100_000_000) if market_cap else None
    
    div_yield = info.get("dividendYield")
    div_yield_pct = (div_yield * 100) if div_yield else None
    
    info = stock.info
    summary_list.append({
        "証券コード":ticker,
        "企業名": jp_name,
        "現在の株価": info.get("currentPrice"),
        "時価総額(億円)": custom_round(market_cap_oku, 0),
        "予想PER(倍)": custom_round(info.get("forwardPE"), 2),
        "PBR(倍)": custom_round(info.get("priceToBook"), 2),
        "配当利回り(%)": custom_round(div_yield_pct, 2),
    })
    
    hist = stock.history(period="1y")
    
    hist.index = hist.index.tz_localize(None)
    
    hist_clean = hist[["Open", "High", "Low", "Close", "Volume"]].copy()
    hist_clean.columns = ["始値", "高値", "安値", "終値", "出来高"]
    
    for col in ["始値", "高値", "安値", "終値"]:
        hist_clean[col] = hist_clean[col].apply(lambda x: custom_round(x, 1))
    hist_clean["出来高"] = hist_clean["出来高"].apply(lambda x: custom_round(x, 0))
    history_dict[jp_name] = hist_clean
    
    time.sleep(1)
    

now_str = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = "stock_report.xlsx"
    
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        
    df_summary = pd.DataFrame(summary_list)
    df_summary.to_excel(writer, sheet_name="企業指標比較", index=False)
        
    for jp_name, df_hist in history_dict.items():
        df_hist.index = pd.to_datetime(df_hist.index).strftime("%Y-%m-%d")
        df_hist.to_excel(writer, sheet_name=jp_name)
        
        worksheet = writer.sheets[jp_name]
        max_row = len(df_hist) + 1
        add_stock_chart(worksheet, jp_name, max_row)
        
    for sheet_name in writer.sheets:
        worksheet = writer.sheets[sheet_name]
        for col in worksheet.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                val_str = str(cell.value or "")
                
                length = sum(2 if ord(c) > 127 else 1 for c in val_str)
                if length > max_length:
                    max_length = length
            worksheet.column_dimensions[col_letter].width = max_length + 3
            
print(f"完了しました。 '{output_file}' が作成されました。")