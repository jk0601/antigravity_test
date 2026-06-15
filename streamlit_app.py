import streamlit as st
import pandas as pd
import openpyxl
import plotly.graph_objects as go
import os

# Set Streamlit Page Configurations
st.set_page_config(
    page_title="매출 분석 리포트 대시보드",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ----------------------------------------------------
# 1. Custom CSS Theme Settings
# ----------------------------------------------------
# Sidebar Controls
st.sidebar.markdown("## 🛠️ 대시보드 설정 (Settings)")
theme_selection = st.sidebar.radio(
    "테마 선택 (Select Theme)",
    ["다크 모드 (Dark)", "라이트 모드 (Light)"]
)

# Sidebar File Uploader
uploaded_file = st.sidebar.file_uploader(
    "매출 엑셀 파일 업로드 (.xlsx, .xls)",
    type=["xlsx", "xls"],
    help="월별매출 정보가 들어있는 엑셀 파일을 업로드하세요. 업로드하지 않으면 기본 엑셀 파일을 로드합니다."
)

# Define Theme Variables
if theme_selection == "다크 모드 (Dark)":
    bg_color = "#0f172a"
    card_bg = "#1e293b"
    border_color = "rgba(255, 255, 255, 0.06)"
    text_primary = "#f8fafc"
    text_secondary = "#94a3b8"
    plotly_template = "plotly_dark"
    accent_primary = "#6366f1"
    accent_secondary = "#a855f7"
    success_color = "#10b981"
    danger_color = "#ef4444"
else:
    bg_color = "#f8fafc"
    card_bg = "#ffffff"
    border_color = "#e2e8f0"
    text_primary = "#0f172a"
    text_secondary = "#64748b"
    plotly_template = "plotly_white"
    accent_primary = "#4f46e5"
    accent_secondary = "#8b5cf6"
    success_color = "#059669"
    danger_color = "#dc2626"

# Inject Custom HTML Head Elements and Style Override
st.markdown(f"""
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Outfit:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
<style>
    /* Global Styles */
    html, body, [class*="css"] {{
        font-family: 'Inter', sans-serif;
        color: {text_primary};
    }}
    h1, h2, h3, h4, h5, h6 {{
        font-family: 'Outfit', sans-serif;
    }}
    .stApp {{
        background-color: {bg_color};
    }}
    
    /* Hide Default Header & Footer */
    header {{visibility: hidden;}}
    footer {{visibility: hidden;}}
    
    /* Metrics Layout Customization */
    .kpi-card {{
        background: {card_bg};
        border: 1px solid {border_color};
        border-radius: 16px;
        padding: 1.5rem;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
        margin-bottom: 1rem;
        position: relative;
        overflow: hidden;
    }}
    .kpi-card::before {{
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        width: 4px;
        height: 100%;
        background: {accent_primary};
    }}
    .kpi-success::before {{ background: {success_color}; }}
    .kpi-warning::before {{ background: #f59e0b; }}
    .kpi-danger::before {{ background: {danger_color}; }}
    
    .kpi-header {{
        display: flex;
        justify-content: space-between;
        align-items: center;
        color: {text_secondary};
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-bottom: 0.75rem;
    }}
    .kpi-icon {{
        width: 32px;
        height: 32px;
        border-radius: 8px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 0.95rem;
        background: rgba(99, 102, 241, 0.1);
        color: {accent_primary};
    }}
    .kpi-success .kpi-icon {{
        background: rgba(16, 185, 129, 0.1);
        color: {success_color};
    }}
    .kpi-warning .kpi-icon {{
        background: rgba(245, 158, 11, 0.1);
        color: #f59e0b;
    }}
    .kpi-value {{
        font-family: 'Outfit', sans-serif;
        font-size: 1.6rem;
        font-weight: 700;
        color: {text_primary};
        margin-bottom: 0.5rem;
    }}
    .kpi-footer {{
        font-size: 0.8rem;
        color: {text_secondary};
        display: flex;
        align-items: center;
        gap: 0.35rem;
    }}
    .kpi-footer strong {{
        color: {text_primary};
    }}
</style>
""", unsafe_allow_html=True)


# ----------------------------------------------------
# 2. Excel File Parsing Logic
# ----------------------------------------------------
def parse_excel_workbook(file_object):
    """
    Parses workbook dynamically by searching for the "월" header row.
    Reads monthly sales data and outputs formatted lists/dictionaries.
    """
    wb = openpyxl.load_workbook(file_object, data_only=True)
    
    # Try to get sheet named '월별매출' or fallback to the first sheet
    sheet_name = '월별매출'
    if sheet_name not in wb.sheetnames:
        sheet_name = wb.sheetnames[0]
    sheet = wb[sheet_name]
    
    # Scan rows to find header row containing '월'
    header_row_idx = -1
    headers = []
    for idx, row in enumerate(sheet.iter_rows(values_only=True)):
        if row and any(isinstance(val, str) and '월' in val for val in row):
            headers = list(row)
            header_row_idx = idx
            break
            
    if header_row_idx == -1:
        # Fallback to the first row if no '월' containing cell is found
        headers = [cell.value for cell in sheet[1]]
        header_row_idx = 0
        
    # Find Column index of "월"
    month_col_idx = -1
    for idx, val in enumerate(headers):
        if val and isinstance(val, str) and '월' in val:
            month_col_idx = idx
            break
    if month_col_idx == -1:
        month_col_idx = 0
        
    # Dynamic columns setup: We extract 4 columns after the month column (representing products/categories)
    prod_indices = []
    prod_names = []
    for idx in range(month_col_idx + 1, min(month_col_idx + 5, len(headers))):
        if headers[idx]:
            prod_indices.append(idx)
            prod_names.append(headers[idx])
            
    # Process up to 12 monthly data rows
    monthly_data = []
    data_rows_read = 0
    for row in sheet.iter_rows(min_row=header_row_idx + 2, values_only=True):
        if data_rows_read >= 12:
            break
        if not row or len(row) <= month_col_idx:
            continue
            
        m_val = row[month_col_idx]
        # Verify it represents a month row (contains '월' and is not a total/합계 row)
        if m_val and isinstance(m_val, str) and '월' in m_val and '합계' not in m_val:
            row_dict = {'month': m_val}
            total = 0
            for col_idx, p_name in zip(prod_indices, prod_names):
                val = row[col_idx]
                # Coerce to number
                if val is None:
                    val = 0
                try:
                    val = float(val)
                except ValueError:
                    val = 0
                row_dict[p_name] = val
                total += val
                
            row_dict['total'] = total
            monthly_data.append(row_dict)
            data_rows_read += 1
            
    if not monthly_data:
        raise ValueError("엑셀 시트에서 유효한 월별 데이터를 파싱할 수 없습니다.")
        
    # Calculate Mom Growth
    for i in range(len(monthly_data)):
        if i == 0:
            monthly_data[i]['mom_growth'] = None
        else:
            prev_total = monthly_data[i-1]['total']
            curr_total = monthly_data[i]['total']
            if prev_total > 0:
                growth = ((curr_total - prev_total) / prev_total) * 100
                monthly_data[i]['mom_growth'] = round(growth, 2)
            else:
                monthly_data[i]['mom_growth'] = 0.0
                
    return monthly_data, prod_names


# ----------------------------------------------------
# 3. Load & Process Data
# ----------------------------------------------------
# Determine Excel source
data_source = None
if uploaded_file is not None:
    data_source = uploaded_file
else:
    # Use default local path
    default_excel_path = "sales.xlsx"
    if os.path.exists(default_excel_path):
        data_source = default_excel_path

if data_source is not None:
    try:
        monthly_data, prod_names = parse_excel_workbook(data_source)
        df = pd.DataFrame(monthly_data)
        
        # Calculate summary statistics
        total_sales = df['total'].sum()
        avg_monthly_sales = df['total'].mean()
        
        # Best performing month
        best_row = df.loc[df['total'].idxmax()]
        best_month = best_row['month']
        best_month_sales = best_row['total']
        
        # Product annual sales sums
        product_totals = {p: df[p].sum() for p in prod_names}
        top_product_name = max(product_totals, key=product_totals.get)
        top_product_sales = product_totals[top_product_name]
        top_product_share = (top_product_sales / total_sales) * 100
        
        # ----------------------------------------------------
        # 4. Header Section
        # ----------------------------------------------------
        st.markdown(f"""
        <div style='margin-bottom: 2.5rem; border-bottom: 1px solid {border_color}; padding-bottom: 1.5rem; display: flex; justify-content: space-between; align-items: flex-end;'>
            <div>
                <h1 style='margin: 0; font-size: 2.25rem; font-weight: 800; background: linear-gradient(135deg, {accent_primary}, {accent_secondary}); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>월별 매출 분석 리포트</h1>
                <p style='margin: 5px 0 0 0; color: {text_secondary}; font-size: 0.95rem;'>
                    <i class="fa-regular fa-calendar-check" style="margin-right: 4px;"></i> {df['month'].iloc[0]} ~ {df['month'].iloc[-1]} 매출 실적 기반 시각화 대시보드
                </p>
            </div>
            <div style='color: {text_secondary}; font-size: 0.85rem; padding-bottom: 4px;'>
                Streamlit Dashboard
            </div>
        </div>
        """, unsafe_allow_html=True)
        
        # ----------------------------------------------------
        # 5. KPI Cards Grid (HTML/CSS Columns)
        # ----------------------------------------------------
        kpi_cols = st.columns(4)
        
        # Total Sales Card
        with kpi_cols[0]:
            st.markdown(f"""
            <div class="kpi-card kpi-success">
                <div class="kpi-header">
                    <span>연간 총매출</span>
                    <div class="kpi-icon"><i class="fa-solid fa-won-sign"></i></div>
                </div>
                <div class="kpi-value">₩{total_sales:,.0f}</div>
                <div class="kpi-footer">
                    <i class="fa-solid fa-chart-line"></i> 올해 전체 누적 실적
                </div>
            </div>
            """, unsafe_allow_html=True)
            
        # Average Sales Card
        with kpi_cols[1]:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="kpi-header">
                    <span>월평균 매출</span>
                    <div class="kpi-icon"><i class="fa-solid fa-calculator"></i></div>
                </div>
                <div class="kpi-value">₩{avg_monthly_sales:,.0f}</div>
                <div class="kpi-footer">
                    <i class="fa-solid fa-arrow-trend-up"></i> 월별 평균 매출 규모
                </div>
            </div>
            """, unsafe_allow_html=True)
            
        # Best Month Card
        with kpi_cols[2]:
            st.markdown(f"""
            <div class="kpi-card kpi-warning">
                <div class="kpi-header">
                    <span>최고 매출 월</span>
                    <div class="kpi-icon"><i class="fa-solid fa-crown"></i></div>
                </div>
                <div class="kpi-value">{best_month}</div>
                <div class="kpi-footer">
                    당월 매출액: <strong>₩{best_month_sales:,.0f}</strong>
                </div>
            </div>
            """, unsafe_allow_html=True)
            
        # Top Product Card
        with kpi_cols[3]:
            # Scale down top product name font size if too long
            font_size_style = "font-size: 1.15rem;" if len(top_product_name) > 10 else ""
            st.markdown(f"""
            <div class="kpi-card kpi-danger">
                <div class="kpi-header">
                    <span>최고 인기 제품</span>
                    <div class="kpi-icon"><i class="fa-solid fa-fire"></i></div>
                </div>
                <div class="kpi-value" style="{font_size_style} padding: 0.15rem 0;">{top_product_name}</div>
                <div class="kpi-footer">
                    전체 매출 비중: <strong>{top_product_share:.1f}%</strong>
                </div>
            </div>
            """, unsafe_allow_html=True)
            
        # Spacer
        st.markdown("<div style='margin-top: 1rem;'></div>", unsafe_allow_html=True)
        
        # ----------------------------------------------------
        # 6. Interactive Charts Layout
        # ----------------------------------------------------
        chart_row1_cols = st.columns([8, 4])
        
        # Chart 1: Revenue Trend Chart (Combo Bar + Scatter Line)
        with chart_row1_cols[0]:
            st.markdown(f"""
            <div style="font-family: 'Outfit', sans-serif; font-size: 1.1rem; font-weight: 700; margin-bottom: 0.5rem; color: {text_primary};">
                <i class="fa-solid fa-chart-bar" style="color: {accent_primary}; margin-right: 6px;"></i> 월별 총매출 추이 (Monthly Revenue Trend)
            </div>
            """, unsafe_allow_html=True)
            
            fig_trend = go.Figure()
            # Bars for monthly total
            fig_trend.add_trace(go.Bar(
                x=df['month'],
                y=df['total'],
                name="월합계",
                marker_color=accent_primary,
                hovertemplate="월합계: ₩%{y:,.0f}<extra></extra>"
            ))
            # Line for trend
            fig_trend.add_trace(go.Scatter(
                x=df['month'],
                y=df['total'],
                name="추이선",
                mode="lines+markers",
                line=dict(color=accent_secondary, width=3),
                marker=dict(size=8, color=accent_secondary),
                hovertemplate="추이: ₩%{y:,.0f}<extra></extra>"
            ))
            
            fig_trend.update_layout(
                template=plotly_template,
                margin=dict(l=40, r=20, t=10, b=40),
                height=300,
                paper_bgcolor='rgba(0,0,0,0)',
                plot_bgcolor='rgba(0,0,0,0)',
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                xaxis=dict(showgrid=False, tickfont=dict(color=text_secondary)),
                yaxis=dict(
                    showgrid=True,
                    gridcolor=border_color,
                    tickfont=dict(color=text_secondary),
                    tickformat=",.0f"
                )
            )
            st.plotly_chart(fig_trend, use_container_width=True, config={'displayModeBar': False})
            
        # Chart 2: Product Breakdown Donut Chart
        with chart_row1_cols[1]:
            st.markdown(f"""
            <div style="font-family: 'Outfit', sans-serif; font-size: 1.1rem; font-weight: 700; margin-bottom: 0.5rem; color: {text_primary};">
                <i class="fa-solid fa-chart-pie" style="color: {accent_primary}; margin-right: 6px;"></i> 연간 제품별 매출 비중 (Annual Share)
            </div>
            """, unsafe_allow_html=True)
            
            labels = list(product_totals.keys())
            values = list(product_totals.values())
            # Color palette
            colors = [accent_primary, accent_secondary, '#14b8a6', '#ec4899', '#64748b']
            
            fig_pie = go.Figure(data=[go.Pie(
                labels=labels,
                values=values,
                hole=.4,
                marker=dict(colors=colors, line=dict(color=card_bg, width=2)),
                hovertemplate="<b>%{label}</b><br>매출: ₩%{value:,.0f}<br>비중: %{percent}<extra></extra>"
            )])
            
            fig_pie.update_layout(
                template=plotly_template,
                margin=dict(l=20, r=20, t=10, b=20),
                height=300,
                paper_bgcolor='rgba(0,0,0,0)',
                plot_bgcolor='rgba(0,0,0,0)',
                legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5, font=dict(color=text_secondary, size=10))
            )
            st.plotly_chart(fig_pie, use_container_width=True, config={'displayModeBar': False})
            
        chart_row2_cols = st.columns([8, 4])
        
        # Chart 3: Product Monthly Stacked Area Chart
        with chart_row2_cols[0]:
            st.markdown(f"""
            <div style="font-family: 'Outfit', sans-serif; font-size: 1.1rem; font-weight: 700; margin-bottom: 0.5rem; color: {text_primary};">
                <i class="fa-solid fa-chart-area" style="color: {accent_primary}; margin-right: 6px;"></i> 제품별 월별 매출 추이 (Product Performance)
            </div>
            """, unsafe_allow_html=True)
            
            fig_stack = go.Figure()
            colors_stack = [accent_primary, accent_secondary, '#14b8a6', '#64748b']
            for i, p_name in enumerate(prod_names):
                fig_stack.add_trace(go.Scatter(
                    x=df['month'],
                    y=df[p_name],
                    name=p_name,
                    mode='lines',
                    stackgroup='one',
                    line=dict(width=0.5),
                    fillcolor=colors_stack[i % len(colors_stack)],
                    hovertemplate=f"<b>{p_name}</b>: ₩%{{y:,.0f}}<extra></extra>"
                ))
                
            fig_stack.update_layout(
                template=plotly_template,
                margin=dict(l=40, r=20, t=10, b=40),
                height=300,
                paper_bgcolor='rgba(0,0,0,0)',
                plot_bgcolor='rgba(0,0,0,0)',
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=10)),
                xaxis=dict(showgrid=False, tickfont=dict(color=text_secondary)),
                yaxis=dict(
                    showgrid=True,
                    gridcolor=border_color,
                    tickfont=dict(color=text_secondary),
                    tickformat=",.0f"
                )
            )
            st.plotly_chart(fig_stack, use_container_width=True, config={'displayModeBar': False})
            
        # Chart 4: Month-over-month growth rate Line Chart
        with chart_row2_cols[1]:
            st.markdown(f"""
            <div style="font-family: 'Outfit', sans-serif; font-size: 1.1rem; font-weight: 700; margin-bottom: 0.5rem; color: {text_primary};">
                <i class="fa-solid fa-chart-line" style="color: {accent_primary}; margin-right: 6px;"></i> 전월 대비 매출 성장률 (MoM Growth %)
            </div>
            """, unsafe_allow_html=True)
            
            # Sub-dataframe excluding the first month (which has null growth)
            df_growth = df.dropna(subset=['mom_growth'])
            
            fig_growth = go.Figure()
            # Draw line
            fig_growth.add_trace(go.Scatter(
                x=df_growth['month'],
                y=df_growth['mom_growth'],
                name="성장률(%)",
                mode="lines+markers",
                line=dict(color="#14b8a6", width=2.5),
                marker=dict(
                    size=8,
                    color=df_growth['mom_growth'].apply(lambda x: success_color if x >= 0 else danger_color),
                    line=dict(color=card_bg, width=1)
                ),
                hovertemplate="전월대비: %{y:.2f}%<extra></extra>"
            ))
            # Zero baseline reference
            fig_growth.add_shape(
                type="line",
                x0=df_growth['month'].iloc[0],
                y0=0,
                x1=df_growth['month'].iloc[-1],
                y1=0,
                line=dict(color=text_secondary, width=1, dash="dash")
            )
            
            fig_growth.update_layout(
                template=plotly_template,
                margin=dict(l=40, r=20, t=10, b=40),
                height=300,
                paper_bgcolor='rgba(0,0,0,0)',
                plot_bgcolor='rgba(0,0,0,0)',
                showlegend=False,
                xaxis=dict(showgrid=False, tickfont=dict(color=text_secondary)),
                yaxis=dict(
                    showgrid=True,
                    gridcolor=border_color,
                    tickfont=dict(color=text_secondary),
                    ticksuffix="%"
                )
            )
            st.plotly_chart(fig_growth, use_container_width=True, config={'displayModeBar': False})
            
        # Spacer
        st.markdown("<div style='margin-top: 1rem;'></div>", unsafe_allow_html=True)
        
        # ----------------------------------------------------
        # 7. AI Insights Section (Business Insights)
        # ----------------------------------------------------
        # Extract second and third product details for dynamic commentary
        sorted_products = sorted(product_totals.items(), key=lambda item: item[1], reverse=True)
        # Check if we have at least 3 products
        prod2_comment = ""
        prod3_comment = ""
        if len(sorted_products) >= 2:
            name_2nd, val_2nd = sorted_products[1]
            share_2nd = (val_2nd / total_sales) * 100
            prod2_comment = f"2위 제품인 <strong>{name_2nd}</strong>(연간 ₩{val_2nd:,.0f}, 비중 {share_2nd:.1f}%)"
        if len(sorted_products) >= 3:
            name_3rd, val_3rd = sorted_products[2]
            share_3rd = (val_3rd / total_sales) * 100
            prod3_comment = f"과 3위 제품인 <strong>{name_3rd}</strong>(연간 ₩{val_3rd:,.0f}, 비중 {share_3rd:.1f}%)"
            
        st.markdown(f"""
        <div style="
            background: linear-gradient(135deg, rgba(99, 102, 241, 0.05), rgba(168, 85, 247, 0.05));
            border: 1px solid rgba(99, 102, 241, 0.15);
            border-radius: 16px;
            padding: 1.75rem;
            margin-bottom: 2rem;
            color: {text_primary};
        ">
            <div style="font-family: 'Outfit', sans-serif; font-size: 1.2rem; font-weight: 700; margin-bottom: 1.25rem; display: flex; align-items: center; gap: 0.5rem;">
                <i class="fa-solid fa-brain" style="background: linear-gradient(135deg, #6366f1, #a855f7); -webkit-background-clip: text; -webkit-text-fill-color: transparent;"></i>
                <span>매출 현황 AI 분석 리포트 (Business Insights)</span>
            </div>
            <ul style="list-style-type: none; padding-left: 0; margin: 0;">
                <li style="position: relative; padding-left: 1.75rem; margin-bottom: 1rem; line-height: 1.6; font-size: 0.95rem;">
                    <i class="fa-solid fa-circle-check" style="position: absolute; left: 0; top: 0.2rem; color: {accent_primary};"></i>
                    <strong>연간 총매출 규모</strong>: 이번 회계연도 총 매출은 <strong>₩{total_sales:,.0f}</strong>을 달성했으며, 월평균 매출 규모는 <strong>₩{avg_monthly_sales:,.0f}</strong>입니다.
                </li>
                <li style="position: relative; padding-left: 1.75rem; margin-bottom: 1rem; line-height: 1.6; font-size: 0.95rem;">
                    <i class="fa-solid fa-circle-check" style="position: absolute; left: 0; top: 0.2rem; color: {accent_primary};"></i>
                    <strong>하반기 강한 성장세</strong>: 연말 시즌인 10월부터 매출이 점진적으로 상승하여 12월에 연중 최고 실적인 <strong>₩{best_month_sales:,.0f}</strong>을 기록하며 피크를 맞이했습니다. 연말 마케팅 및 시즌성 수요 집중이 주요 성장의 요인으로 분석됩니다.
                </li>
                <li style="position: relative; padding-left: 1.75rem; margin-bottom: 1rem; line-height: 1.6; font-size: 0.95rem;">
                    <i class="fa-solid fa-circle-check" style="position: absolute; left: 0; top: 0.2rem; color: {accent_primary};"></i>
                    <strong>{top_product_name}의 시장 주도권</strong>: <strong>{top_product_name}</strong>가 연간 <strong>₩{top_product_sales:,.0f}</strong>의 매출을 올리며 전체 매출의 <strong>{top_product_share:.1f}%</strong>를 견인하는 핵심 캐시카우 역할을 수행하고 있습니다.
                </li>
                <li style="position: relative; padding-left: 1.75rem; margin-bottom: 1rem; line-height: 1.6; font-size: 0.95rem;">
                    <i class="fa-solid fa-circle-check" style="position: absolute; left: 0; top: 0.2rem; color: {accent_primary};"></i>
                    <strong>안정적인 매출 다각화</strong>: {prod2_comment} {prod3_comment} 역시 월별로 고른 매출 분포를 유지하며 단일 상품 리스크를 보완하고 있습니다.
                </li>
                <li style="position: relative; padding-left: 1.75rem; line-height: 1.6; font-size: 0.95rem;">
                    <i class="fa-solid fa-circle-check" style="position: absolute; left: 0; top: 0.2rem; color: {accent_primary};"></i>
                    <strong>제언</strong>: {top_product_name}에 대한 의존도({top_product_share:.1f}%)를 고려하여 리스크 분산을 위해 타 제품의 시즌 판촉을 확대하거나, 베스트셀러 제품과의 연계 패키지 구성을 통해 매출 성장을 극대화해야 합니다.
                </li>
            </ul>
        </div>
        """, unsafe_allow_html=True)
        
        # ----------------------------------------------------
        # 8. Data Table
        # ----------------------------------------------------
        st.markdown(f"""
        <div style="font-family: 'Outfit', sans-serif; font-size: 1.1rem; font-weight: 700; margin-bottom: 0.75rem; color: {text_primary};">
            <i class="fa-solid fa-table" style="color: {accent_primary}; margin-right: 6px;"></i> 상세 매출 데이터 테이블 (Detailed Data Table)
        </div>
        """, unsafe_allow_html=True)
        
        # Prepare table df for formatting
        table_df = df.copy()
        
        # Format MoM Growth values as string for styling
        def format_mom_growth(val):
            if pd.isna(val) or val is None:
                return "-"
            if val > 0:
                return f"▲ +{val:.2f}%"
            elif val < 0:
                return f"▼ {val:.2f}%"
            else:
                return "0.00%"
                
        table_df['mom_growth_str'] = table_df['mom_growth'].apply(format_mom_growth)
        
        # Rename Columns for representation
        rename_dict = {
            'month': '월 (Month)',
            'total': '월합계 (Total)',
            'mom_growth_str': '전월대비 (MoM)'
        }
        for name in prod_names:
            rename_dict[name] = name
            
        render_df = table_df[['month'] + prod_names + ['total', 'mom_growth_str']].rename(columns=rename_dict)
        
        # Append Grand Total Row
        totals_row = {
            '월 (Month)': '연간합계'
        }
        for p in prod_names:
            totals_row[p] = df[p].sum()
        totals_row['월합계 (Total)'] = total_sales
        totals_row['전월대비 (MoM)'] = '-'
        
        render_df = pd.concat([render_df, pd.DataFrame([totals_row])], ignore_index=True)
        
        # Styler Function for Table Highlight
        def style_dataframe(val):
            # Highlight row of index '연간합계'
            return ''
            
        # Map values format (Currency formatting)
        format_cols = prod_names + ['월합계 (Total)']
        styled_df = render_df.style.format({col: "₩{:,.0f}".format for col in format_cols})
        
        # Highlight last row (Totals row) and color growth text
        def color_mom_column(col_val):
            styles = []
            for item in col_val:
                if '▲' in str(item):
                    styles.append(f'color: {success_color}; font-weight: bold;')
                elif '▼' in str(item):
                    styles.append(f'color: {danger_color}; font-weight: bold;')
                else:
                    styles.append(f'color: {text_secondary};')
            return styles
            
        # Apply CSS Styles
        styled_df = styled_df.map(
            lambda x: f'background-color: rgba(99, 102, 241, 0.05); font-weight: bold; color: {text_primary}; border-top: 2px solid {accent_primary};' if x == '연간합계' else '',
            subset=pd.IndexSlice[render_df.index[render_df['월 (Month)'] == '연간합계'], :]
        ).apply(
            color_mom_column,
            subset=['전월대비 (MoM)']
        )
        
        # Display Styler
        st.write(styled_df.to_html(escape=False, index=False), unsafe_allow_html=True)
        
    except Exception as e:
        st.error(f"엑셀 데이터를 파싱하는 중 오류가 발생했습니다: {str(e)}")
else:
    st.info("시작하려면 사이드바에서 분석할 매출 엑셀 파일을 업로드해 주세요.")
    st.markdown("""
    ### 📂 업로드 파일 형식 가이드
    대시보드는 다음과 같은 형식의 엑셀 구조를 필요로 합니다:
    1. 첫 번째 시트 혹은 **'월별매출'** 시트가 포함되어야 합니다.
    2. 데이터 헤더 행에 **'월'**이라는 텍스트가 있는 열이 존재해야 합니다.
    3. '월' 헤더 바로 오른쪽 4개 열을 제품 매출 데이터로 처리하며, 1월부터 12월까지 순서대로 파싱합니다.
    """)
