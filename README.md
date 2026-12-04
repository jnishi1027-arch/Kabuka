# 国内大手企業 株価・財務指標 自動レポート作成ツール:: https://kabuka-lbrwwfiljhmqu5md2u2rtm.streamlit.app/

指定した国内上場企業の最新財務指標（現在値・時価総額・PER・PBR・配当利回り）と過去3ヶ月間の株価推移データを自動取得し、グラフ付きのExcelレポートとして出力するPythonツールです。

## 主な機能
- **企業指標の一括取得・比較表作成**：複数企業の最新指標を自動取得し、1枚目のシートにサマリー表として出力
- **日次株価データのシート別出力**：各企業ごとの四本値（始値・高値・安値・終値）と出来高を個別シートに自動整理
- **推移グラフの自動描画**：各企業のシート内に終値の折れ線グラフ（目盛り・軸ラベル・線色統一済み）を自動挿入
- **Excelレイアウト自動整形**：正確な四捨五入処理、日付フォーマット統一、および全列の列幅自動調整により、開いてすぐ閲覧可能な状態で出力

## 使用技術
- Python 3.x
- `yfinance`（株価・財務データの取得）
- `pandas`（データ加工・集計・Excel出力）
- `openpyxl`（Excelシートの列幅調整・折れ線グラフの自動描画）

## セットアップ・実行手順

1. リポジトリをクローン（またはダウンロード）
   ```bash
   git clone [https://github.com/あなたのユーザー名/Kabuka.git](https://github.com/あなたのユーザー名/Kabuka.git)
   cd Kabuka


   <img width="1830" height="384" alt="スクリーンショット 2026-12-04 101755" src="https://github.com/user-attachments/assets/c4b7c1d5-6e63-4344-a7d4-269a80dbbb1b" />

   <img width="1536" height="960" alt="スクリーンショット 2026-12-04 101819" src="https://github.com/user-attachments/assets/e107a227-5d61-41c2-a2af-f7e298dd3dc0" />

   <img width="1496" height="676" alt="スクリーンショット 2026-12-04 101853" src="https://github.com/user-attachments/assets/78a0e098-76c5-4b19-a04c-032249a64acd" />


