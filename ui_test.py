import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io # ← これが「空宙でファイルを作る」ための魔法のパーツです

st.title("📊 売上データ自動集計＆帳票出力ツール")
st.write("手元のCSVファイルをアップロードすると、集計済みの美しいExcel帳票をダウンロードできます。")

# 1. ファイルアップロード
uploaded_file = st.file_uploader("ここにCSVファイルをドロップ", type=["csv"])

if uploaded_file is not None:
    # 2. データの自動集計
    df = pd.read_csv(uploaded_file)
    df["売上金額"] = df["単価"] * df["個数"]
    summary = df.groupby("商品名")[["個数", "売上金額"]].sum().reset_index()
    
    st.success("データの集計が完了しました！")
    
    # 画面にはプレビューとグラフだけ表示
    col1, col2 = st.columns(2)
    with col1:
        st.write("▼ 集計結果プレビュー")
        st.dataframe(summary)
    with col2:
        st.write("▼ 売上金額グラフ")
        st.bar_chart(summary, x="商品名", y="売上金額")
    
    # =========================================================
    # 3. Excelファイルを「メモリ上」で作成する
    # =========================================================
    output = io.BytesIO() # 空宙の作業スペースを用意
    wb = Workbook()
    ws = wb.active
    ws.title = "売上報告書"
    
    # 書式の準備
    font_title = Font(name="游ゴシック", size=16, bold=True, color="003366")
    font_header = Font(name="游ゴシック", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(patternType="solid", fgColor="003366")
    align_center = Alignment(horizontal="center", vertical="center")
    border_thin = Border(left=Side(style="thin"), right=Side(style="thin"), 
                         top=Side(style="thin"), bottom=Side(style="thin"))
    
    # タイトルとヘッダーの書き込み
    ws["A1"] = "月間売上報告書"
    ws["A1"].font = font_title
    headers = ["商品名", "販売総数", "合計売上金額"]
    ws.append([]) # 空行
    ws.append(headers)
    
    for col_num in range(1, 4):
        c = ws.cell(row=3, column=col_num)
        c.font = font_header
        c.fill = fill_header
        c.alignment = align_center
        c.border = border_thin

    # 集計データ（summary）を1行ずつExcelに流し込む
    current_row = 4
    for index, row in summary.iterrows():
        ws.cell(row=current_row, column=1, value=row["商品名"]).border = border_thin
        ws.cell(row=current_row, column=2, value=row["個数"]).border = border_thin
        
        # 金額セルにはカンマ区切りを設定
        amount_cell = ws.cell(row=current_row, column=3, value=row["売上金額"])
        amount_cell.border = border_thin
        amount_cell.number_format = '#,##0'
        
        current_row += 1

    # 列幅の自動調整
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = 15

    # メモリ上のスペース(output)にExcelを保存する
    wb.save(output)

    # =========================================================
    # 4. ダウンロードボタンの表示
    # =========================================================
    st.write("---")
    st.write("▼ 以下のボタンから、実務用フォーマットのExcel帳票をダウンロードできます")
    
    # たったこの1ブロックで、完璧なダウンロードボタンが出現します
    st.download_button(
        label="📥 美しいExcel帳票をダウンロード",
        data=output.getvalue(),
        file_name="売上集計レポート.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )