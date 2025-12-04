import streamlit as st
import pandas as pd
import io
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# --- 頁面設定 ---
st.set_page_config(page_title="模具機台適配分析系統", page_icon="🏭")

st.title("🏭 模具機台適配性分析系統")
st.markdown("### 這是您的專屬分析工具")
st.markdown("請上傳原始的 `.csv` 或 `.xlsx` 紀錄表，系統將自動分析出最佳生產策略。")

# --- 核心邏輯函數 (跟之前一樣，但包裝起來) ---
def process_data(df):
    # 1. 資料清洗
    # 移除不良 > 成型的異常資料
    df = df[df['不良回次'] <= df['成型回次']].copy()
    
    # 2. 邏輯運算
    # 處理分母為0
    df['不良率'] = df.apply(lambda x: 0 if x['成型回次'] == 0 else x['不良回次']/x['成型回次'], axis=1)
    
    # Grouping
    grouped = df.groupby(['模具編號', '機台號碼']).agg(
        總產量=('成型回次', 'sum'),
        總不良=('不良回次', 'sum')
    ).reset_index()
    
    grouped['平均不良率'] = grouped.apply(lambda x: 0 if x['總產量'] == 0 else (x['總不良']/x['總產量'])*100, axis=1)

    results = []
    for mold, group in grouped.groupby('模具編號'):
        # 產量優先
        vol_sorted = group.sort_values(by='總產量', ascending=False)
        vol_leader = vol_sorted.iloc[0]
        
        # 品質優先 (不良率低優先，若一樣則看產量)
        qual_sorted = group.sort_values(by=['平均不良率', '總產量'], ascending=[True, False])
        qual_leader = qual_sorted.iloc[0]
        
        # 機台列表字串
        machines_list = []
        for _, row in vol_sorted.iterrows():
            machines_list.append(f"{row['機台號碼']}({row['平均不良率']:.2f}%)")
        machines_str = ", ".join(machines_list)
        
        # 備註邏輯
        v_mach = vol_leader['機台號碼']
        v_rate = vol_leader['平均不良率']
        q_mach = qual_leader['機台號碼']
        q_rate = qual_leader['平均不良率']
        
        note = "產量最高"
        if v_mach != q_mach:
            if v_rate > 0 and q_rate == 0:
                note = f"⚠️ 產量王{v_mach}有不良({v_rate:.2f}%)，建議考慮品質王{q_mach}"
            elif v_rate > q_rate:
                note = f"⚠️ {v_mach}不良率較高({v_rate:.2f}%)，{q_mach}較穩({q_rate:.2f}%)"
        
        results.append({
            '模具編號': mold,
            '最適合機台(產量優先)': v_mach,
            '產量優先_不良率': f"{v_rate:.2f}%",
            '最適合機台(品質優先)': q_mach,
            '品質優先_不良率': f"{q_rate:.2f}%",
            '曾使用機台(含不良率)': machines_str,
            '分析備註': note
        })
        
    return pd.DataFrame(results)

# --- Excel 美化函數 ---
def to_excel_download(df):
    output = io.BytesIO()
    # 使用 openpyxl 引擎寫入
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='分析結果')
        workbook = writer.book
        worksheet = writer.sheets['分析結果']
        
        # 定義樣式
        header_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                             top=Side(style='thin'), bottom=Side(style='thin'))
        
        # 處理 Header
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
        # 處理內容
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical='center')
                
        # 自動調整欄寬 (簡單版估算)
        for column_cells in worksheet.columns:
            length = max(len(str(cell.value)) for cell in column_cells)
            # 中文要加權計算寬度
            adjusted_width = (length + 2) * 1.5
            worksheet.column_dimensions[get_column_letter(column_cells[0].column)].width = adjusted_width

    return output.getvalue()

# --- 介面互動區 ---
uploaded_file = st.file_uploader("請上傳檔案 (支援 CSV 或 Excel)", type=['csv', 'xlsx'])

if uploaded_file is not None:
    try:
        # 讀取檔案
        if uploaded_file.name.endswith('.csv'):
            df_input = pd.read_csv(uploaded_file)
        else:
            df_input = pd.read_excel(uploaded_file)
            
        st.success(f"成功讀取檔案！包含 {len(df_input)} 筆資料。")
        
        # 執行分析
        with st.spinner('正在進行 AI 分析運算中...'):
            result_df = process_data(df_input)
            
        # 顯示預覽
        st.subheader("📊 分析結果預覽")
        st.dataframe(result_df.head(10))
        
        # 製作下載按鈕
        excel_data = to_excel_download(result_df)
        
        st.download_button(
            label="📥 下載完整 Excel 分析報表",
            data=excel_data,
            file_name='模具機台智能分析結果.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        st.error(f"發生錯誤，請檢查檔案格式。\n錯誤訊息: {e}")

else:
    st.info("請上傳檔案以開始分析。")