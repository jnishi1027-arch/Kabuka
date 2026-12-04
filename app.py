from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
import io
import time
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import ChartLines
import pandas as pd
import streamlit as st
import yfinance as yf

# ページ設定
st.set_page_config(page_title="株価・財務指標レポート生成ツール", layout="wide")


def custom_round(value, digit=0):
  if value is None or pd.isna(value):
    return None
  d_val = Decimal(str(value))
  if digit > 0:
    target = "0." + "0" * (digit - 1) + "1"
  elif digit == 0:
    target = "1"
  else:
    target = f"1E+{abs(digit)}"
  rounded = d_val.quantize(Decimal(target), rounding=ROUND_HALF_UP)
  return int(rounded) if digit <= 0 else float(rounded)


def add_stock_chart(worksheet, company_name, max_row):
  chart = LineChart()
  chart.title = f"{company_name} 株価推移（終値）"
  chart.style = 10
  chart.legend = None
  chart.width = 20
  chart.height = 11

  chart.y_axis.title = "株価 (円)"
  chart.y_axis.delete = False
  chart.y_axis.majorGridlines = ChartLines()
  chart.y_axis.majorTickMark = "out"
  chart.y_axis.number_format = "#,##0"

  chart.x_axis.title = "日付"
  chart.x_axis.delete = False
  chart.x_axis.majorTickMark = "out"
  chart.x_axis.tickLblSkip = 5

  data = Reference(worksheet, min_col=5, min_row=1, max_row=max_row)
  dates = Reference(worksheet, min_col=1, min_row=2, max_row=max_row)

  chart.add_data(data, titles_from_data=True)
  chart.set_categories(dates)

  line = chart.series[0].graphicalProperties.line
  line.solidFill = "1F4E78"
  line.width = 25000

  worksheet.add_chart(chart, "H2")


# --- ここからWebアプリの画面（UI）構築 ---
st.title("📈 国内企業 株価・財務指標 レポート自動生成ツール")
st.write(
    "証券コードを入力すると、最新の財務指標と株価推移を取得し、**折れ線グラフ付きのExcelファイル**を自動生成します。"
)

# サイドバーに入力欄を配置
st.sidebar.header("取得条件の設定")
default_tickers = (
    "7203.T:トヨタ自動車\n6758.T:ソニーグループ\n8306.T:三菱UFJフィナンシャルG"
)
tickers_input = st.sidebar.text_area(
    "証券コード:企業名（1行に1社）", value=default_tickers, height=150
)
period = st.sidebar.selectbox(
    "株価の取得期間", ["1mo", "3mo", "6mo", "1y"], index=1
)

if st.sidebar.button("レポートを作成する", type="primary"):
  # 入力されたテキストを辞書に変換
  companies = {}
  for line in tickers_input.strip().split("\n"):
    if ":" in line:
      t, name = line.split(":", 1)
      companies[t.strip()] = name.strip()
    elif line.strip():
      companies[line.strip()] = line.strip()

  if not companies:
    st.error("証券コードを1つ以上入力してください。")
  else:
    summary_list = []
    history_dict = {}
    progress_bar = st.progress(0)
    status_text = st.empty()

    total = len(companies)
    for idx, (ticker, jp_name) in enumerate(companies.items()):
      status_text.text(f"データ取得中... ({idx + 1}/{total}): {jp_name}")
      stock = yf.Ticker(ticker)

  # 1. 先に株価履歴を取得（クラウド環境でもブロックされにくい）
      hist = stock.history(period=period)
      latest_close = None
      if not hist.empty:
        latest_close = hist["Close"].iloc[-1]
        hist.index = hist.index.tz_localize(None)
        hist_clean = hist[["Open", "High", "Low", "Close", "Volume"]].copy()
        hist_clean.columns = ["始値", "高値", "安値", "終値", "出来高"]
        for col in ["始値", "高値", "安値", "終値"]:
          hist_clean[col] = hist_clean[col].apply(lambda x: custom_round(x, 1))
        hist_clean["出来高"] = hist_clean["出来高"].apply(
            lambda x: custom_round(x, 0)
        )
        history_dict[jp_name] = hist_clean

  # 2. 企業詳細情報の取得（失敗しても止まらないよう例外処理）
      try:
        info = stock.info or {}
      except Exception:
        info = {}

  # 現在値：infoから取れなければ履歴の最新終値を使用
      current_price = (
          info.get("currentPrice")
          or info.get("regularMarketPrice")
          or latest_close
      )

  # 時価総額：infoから取れなければfast_infoから取得を試みる
      market_cap = info.get("marketCap")
      if not market_cap:
        try:
          market_cap = stock.fast_info.get("marketCap")
        except Exception:
          market_cap = None
      market_cap_oku = (market_cap / 100_000_000) if market_cap else None

      div_yield = info.get("dividendYield")
      div_yield_pct = (div_yield * 100) if div_yield else None

      summary_list.append({
          "証券コード": ticker,
          "企業名": jp_name,
          "現在値(円)": custom_round(current_price, 1),
          "時価総額(億円)": custom_round(market_cap_oku, 0),
          "予想PER(倍)": custom_round(info.get("forwardPE"), 2),
          "PBR(倍)": custom_round(info.get("priceToBook"), 2),
          "配当利回り(%)": custom_round(div_yield_pct, 2),
      })

      progress_bar.progress((idx + 1) / total)
      time.sleep(0.5)

    status_text.text("Excelファイルを生成中...")

    # メモリ上にExcelファイルを作成（サーバーにゴミファイルを残さない実務テクニック）
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
      df_summary = pd.DataFrame(summary_list)
      df_summary.to_excel(writer, sheet_name="企業指標比較", index=False)

      for jp_name, df_hist in history_dict.items():
        # シート名に使えない文字を除去し31文字以内に制限
        safe_sheet_name = jp_name[:31]
        df_hist.index = pd.to_datetime(df_hist.index).strftime("%Y-%m-%d")
        df_hist.to_excel(writer, sheet_name=safe_sheet_name)

        worksheet = writer.sheets[safe_sheet_name]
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

    status_text.empty()
    st.success("レポートの作成が完了しました！")

    # ブラウザ上にも比較表をプレビュー表示
    st.subheader("📊 企業指標比較サマリー")
    st.dataframe(df_summary, use_container_width=True)

    # Excelダウンロードボタンを表示
    now_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    st.download_button(
        label="📥 グラフ付きExcelレポートをダウンロード",
        data=output.getvalue(),
        file_name=f"stock_report_{now_str}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )