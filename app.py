# Streamlit Cash Conversion Cycle (CCC) Analysis App
# Requirements: streamlit, plotly, pandas, python-docx
# Install: pip install streamlit plotly pandas python-docx

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
from io import BytesIO
from docx import Document
from docx.shared import Pt
import base64

st.set_page_config(page_title="Cash Conversion Cycle Analyzer", layout="wide")

# Inject Tailwind CSS (via CDN) for aesthetic — note: Streamlit may sandbox some styles.
TAILWIND = """
<link href="https://cdnjs.cloudflare.com/ajax/libs/tailwindcss/2.2.19/tailwind.min.css" rel="stylesheet">
<style>
/* Some small overrides to integrate Tailwind with Streamlit components */
.stApp { font-family: Inter, ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial; }
.card { background: white; border-radius: 12px; box-shadow: 0 6px 18px rgba(0,0,0,0.08); padding: 18px; }
.metric-title { font-size: 14px; color: #6b7280; }
.metric-value { font-size: 24px; font-weight: 700; }
.small { font-size: 12px; color: #6b7280; }
</style>
"""
st.markdown(TAILWIND, unsafe_allow_html=True)

# --- Helper functions ---
def calc_ccc(dso, dio, dpo):
    return dso + dio - dpo

def receivables_from_revenue(revenue, dso):
    return (dso / 365.0) * revenue

def inventory_from_cogs(cogs, dio):
    return (dio / 365.0) * cogs

def payables_from_cogs(cogs, dpo):
    return (dpo / 365.0) * cogs

def working_capital_req(revenue, cogs, dso, dio, dpo):
    rec = receivables_from_revenue(revenue, dso)
    inv = inventory_from_cogs(cogs, dio)
    pay = payables_from_cogs(cogs, dpo)
    wc = rec + inv - pay
    return dict(receivables=rec, inventory=inv, payables=pay, working_capital=wc)

# Simple color helper based on relative performance: lower CCC is better
def performance_color(value, benchmark, invert=False):
    # For CCC lower is better -> invert=False
    # For components where higher is better (not used here), invert=True
    diff = value - benchmark
    # percent
    if benchmark == 0:
        pct = 0
    else:
        pct = diff / benchmark
    if invert:
        pct = -pct
    if pct <= -0.10:
        return "#16a34a"  # green
    elif pct <= 0.05:
        return "#f59e0b"  # yellow
    else:
        return "#dc2626"  # red

# Industry benchmark defaults (example/sample values — adjust for your data)
INDUSTRY_BENCHMARKS = {
    'Manufacturing': {'DSO': 60, 'DIO': 90, 'DPO': 45},
    'SaaS': {'DSO': 45, 'DIO': 10, 'DPO': 30},
    'Professional Services': {'DSO': 50, 'DIO': 20, 'DPO': 40},
    'Retail': {'DSO': 30, 'DIO': 60, 'DPO': 35},
    'Wholesale/Distribution': {'DSO': 40, 'DIO': 50, 'DPO': 40},
    'Default': {'DSO': 45, 'DIO': 45, 'DPO': 40}
}

# Page layout
st.markdown("# Cash Conversion Cycle (CCC) Analyzer")
st.markdown("A forward-looking tool to measure and simulate improvements in cash conversion cycle and working capital.\n\nUse the inputs to model realistic operational improvements and export a summary report.")

# Two-column input layout
with st.form(key='inputs'):
    col1, col2 = st.columns([1,1])
    with col1:
        company = st.text_input('Company name', value='Your Company')
        period = st.text_input('Current period (e.g., Q3 2025)', value='Q3 2025')
        st.markdown('---')
        st.subheader('Main Metrics')
        dso = st.number_input('Days Sales Outstanding (DSO)', min_value=0.0, value=45.0, step=1.0,
                              help='Average days to collect receivables from customers')
        dpo = st.number_input('Days Payable Outstanding (DPO)', min_value=0.0, value=40.0, step=1.0,
                              help='Average days to pay suppliers')
        dio = st.number_input('Days Inventory Outstanding (DIO)', min_value=0.0, value=45.0, step=1.0,
                              help='Average days inventory sits before sale')
    with col2:
        st.subheader('Financials & Benchmark')
        revenue = st.number_input('Annual Revenue (SAR)', min_value=0.0, value=50_000_000.0, step=1000.0,
                                  help='Total annual revenue in Saudi Riyals (SAR)')
        cogs = st.number_input('Annual COGS (SAR)', min_value=0.0, value=30_000_000.0, step=1000.0,
                               help='Annual cost of goods sold (use operating COGS for inventory/payable impacts)')
        industry = st.selectbox('Industry benchmark', options=list(INDUSTRY_BENCHMARKS.keys()), index=0)

    submitted = st.form_submit_button('Run analysis')

if not submitted:
    st.stop()

bench = INDUSTRY_BENCHMARKS.get(industry, INDUSTRY_BENCHMARKS['Default'])
bench_ccc = calc_ccc(bench['DSO'], bench['DIO'], bench['DPO'])

# Calculations
current_ccc = calc_ccc(dso, dio, dpo)
wc = working_capital_req(revenue, cogs, dso, dio, dpo)
bench_wc = working_capital_req(revenue, cogs, bench['DSO'], bench['DIO'], bench['DPO'])

# Dashboard top summary
colA, colB, colC, colD = st.columns(4)
colA.markdown(f"<div class='card'><div class='metric-title'>Company</div><div class='metric-value'>{company}</div><div class='small'>{period}</div></div>", unsafe_allow_html=True)
colB.markdown(f"<div class='card'><div class='metric-title'>Current CCC (days)</div><div class='metric-value'>{current_ccc:.1f}</div><div class='small'>DSO + DIO - DPO</div></div>", unsafe_allow_html=True)
colC.markdown(f"<div class='card'><div class='metric-title'>Working Capital (SAR)</div><div class='metric-value'>{wc['working_capital']:,.0f}</div><div class='small'>Receivables + Inventory - Payables</div></div>", unsafe_allow_html=True)
colD.markdown(f"<div class='card'><div class='metric-title'>Industry CCC (days)</div><div class='metric-value'>{bench_ccc:.1f}</div><div class='small'>{industry}</div></div>", unsafe_allow_html=True)

# Color-coded indicator for CCC vs industry
color = performance_color(current_ccc, bench_ccc)
st.markdown(f"<div class='card' style='margin-top:12px; padding:12px;'><b>Performance vs Industry:</b> <span style='color:{color}; font-weight:700;'>Current CCC is {'better' if current_ccc<bench_ccc else 'worse or equal'} than {industry} benchmark ({bench_ccc:.1f} days)</span></div>", unsafe_allow_html=True)

# Detailed breakdown
st.markdown('---')
st.subheader('Detailed metrics & working capital breakdown')
cols1 = st.columns(3)
cols1[0].metric('DSO (days)', f"{dso:.1f}", delta=f"vs benchmark {bench['DSO']}d")
cols1[1].metric('DIO (days)', f"{dio:.1f}", delta=f"vs benchmark {bench['DIO']}d")
cols1[2].metric('DPO (days)', f"{dpo:.1f}", delta=f"vs benchmark {bench['DPO']}d")

rcv = wc['receivables']
inv = wc['inventory']
pay = wc['payables']

st.write('Receivables (SAR):', f"{rcv:,.0f}")
st.write('Inventory (SAR):', f"{inv:,.0f}")
st.write('Payables (SAR):', f"{pay:,.0f}")

# Visualization: timeline graphic (simple linear representation)
st.subheader('Cash Conversion Cycle timeline')
fig = go.Figure()
# We'll draw three bars on a timeline showing DSO -> DIO and negative for DPO as offset
fig.add_trace(go.Bar(x=[dso], y=['Days'], orientation='h', name='DSO (Receivables)', marker_color='rgba(34,139,230,0.8)'))
fig.add_trace(go.Bar(x=[dio], y=['Days'], orientation='h', name='DIO (Inventory)', marker_color='rgba(60,179,113,0.8)'))
fig.add_trace(go.Bar(x=[-dpo], y=['Days'], orientation='h', name='DPO (Payables)', marker_color='rgba(220,20,60,0.8)'))
fig.update_layout(barmode='relative', height=200, xaxis_title='Days', showlegend=True)
st.plotly_chart(fig, use_container_width=True)

# Bar charts comparing current vs target vs benchmark
st.subheader('Comparison charts')
comparison_df = pd.DataFrame({
    'Metric': ['DSO','DIO','DPO','CCC'],
    'Current': [dso, dio, dpo, current_ccc],
    'Industry': [bench['DSO'], bench['DIO'], bench['DPO'], bench_ccc]
})

# Optimization scenario sliders
st.markdown('---')
st.subheader('Optimization scenarios — model improvements with sliders')
colx, coly, colz = st.columns(3)
with colx:
    dso_delta = st.slider('Reduce DSO by (days)', min_value=0.0, max_value=min(dso,60.0), value=5.0, step=1.0)
with coly:
    dio_delta = st.slider('Reduce DIO by (days)', min_value=0.0, max_value=min(dio,120.0), value=5.0, step=1.0)
with colz:
    dpo_increase = st.slider('Increase DPO by (days)', min_value=0.0, max_value=120.0, value=5.0, step=1.0,
                              help='Increasing DPO delays cash outflows and improves CCC')

# Targets
target_dso = max(0.0, dso - dso_delta)
target_dio = max(0.0, dio - dio_delta)
target_dpo = dpo + dpo_increase

target_ccc = calc_ccc(target_dso, target_dio, target_dpo)

# Working capital impact
current_wc = wc['working_capital']
new_wc_dict = working_capital_req(revenue, cogs, target_dso, target_dio, target_dpo)
new_wc = new_wc_dict['working_capital']
wc_reduction = current_wc - new_wc

# Show target vs current table
st.subheader('Target vs Current (and Industry)')
summary_table = pd.DataFrame({
    'Metric': ['DSO','DIO','DPO','CCC'],
    'Current': [dso, dio, dpo, current_ccc],
    'Target': [target_dso, target_dio, target_dpo, target_ccc],
    'Industry': [bench['DSO'], bench['DIO'], bench['DPO'], bench_ccc]
})
summary_table_display = summary_table.style.format({
    'Current': '{:.1f}', 'Target': '{:.1f}', 'Industry': '{:.1f}'
})
st.dataframe(summary_table, height=200)

# Bar chart for metrics
fig2 = go.Figure()
metrics = ['DSO','DIO','DPO','CCC']
fig2.add_trace(go.Bar(name='Current', x=metrics, y=[dso,dio,dpo,current_ccc]))
fig2.add_trace(go.Bar(name='Target', x=metrics, y=[target_dso,target_dio,target_dpo,target_ccc]))
fig2.add_trace(go.Bar(name='Industry', x=metrics, y=[bench['DSO'],bench['DIO'],bench['DPO'],bench_ccc]))
fig2.update_layout(barmode='group', xaxis_title='Metric', yaxis_title='Days')
st.plotly_chart(fig2, use_container_width=True)

# Summary cards with potential improvement
st.markdown('---')
st.subheader('Summary & potential cash improvement')
col1, col2, col3 = st.columns(3)
col1.metric('Estimated WC reduction (SAR)', f"{wc_reduction:,.0f}")
col2.metric('New Working Capital (SAR)', f"{new_wc:,.0f}")
col3.metric('CCC improvement (days)', f"{current_ccc - target_ccc:.1f}")

# Actionable recommendations (auto-generated, short)
def generate_action_items(dso_curr, dio_curr, dpo_curr, target_dso, target_dio, target_dpo):
    items = []
    # DSO actions
    if target_dso < dso_curr:
        items.append(f"DSO: Tighten credit terms (e.g., reduce net terms), accelerate collections with automated invoicing & e-payments, and run targeted collection campaigns to reduce DSO from {dso_curr:.0f} to {target_dso:.0f} days.")
    else:
        items.append("DSO: Maintain current collection processes, but monitor aging and customer concentration.")
    # DIO actions
    if target_dio < dio_curr:
        items.append(f"DIO: Improve inventory turnover via demand forecasting, just-in-time ordering, and SKU rationalization to reduce DIO from {dio_curr:.0f} to {target_dio:.0f} days.")
    else:
        items.append("DIO: Review slow-moving SKUs and carrying costs.")
    # DPO actions
    if target_dpo > dpo_curr:
        items.append(f"DPO: Negotiate extended supplier terms, centralize payments, and explore dynamic discounting to increase DPO from {dpo_curr:.0f} to {target_dpo:.0f} days.")
    else:
        items.append("DPO: Ensure supplier relationships and early payment discounts are evaluated for net benefit.")
    return items

actions = generate_action_items(dso, dio, dpo, target_dso, target_dio, target_dpo)
for a in actions:
    st.write('- ' + a)

# Export features: generate a Word summary report
st.markdown('---')
st.subheader('Export / Download')

# Function to build .docx report
def build_docx_report(company, period, revenue, cogs, dso, dio, dpo, target_dso, target_dio, target_dpo, wc_reduction, actions):
    doc = Document()
    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)
    doc.add_heading(f'Cash Conversion Cycle Analysis — {company} ({period})', level=1)
    doc.add_paragraph(f'Revenue: SAR {revenue:,.0f}\nCOGS: SAR {cogs:,.0f}\n')
    doc.add_heading('Current metrics', level=2)
    doc.add_paragraph(f'DSO: {dso:.1f} days\nDIO: {dio:.1f} days\nDPO: {dpo:.1f} days\nCurrent CCC: {calc_ccc(dso,dio,dpo):.1f} days')
    doc.add_heading('Industry benchmark', level=2)
    doc.add_paragraph(f"Industry: {industry}\nBenchmark DSO: {bench['DSO']} days, DIO: {bench['DIO']} days, DPO: {bench['DPO']} days, CCC: {bench_ccc:.1f} days")
    doc.add_heading('Optimization scenario', level=2)
    doc.add_paragraph(f"Target DSO: {target_dso:.1f} days\nTarget DIO: {target_dio:.1f} days\nTarget DPO: {target_dpo:.1f} days\nTarget CCC: {calc_ccc(target_dso,target_dio,target_dpo):.1f} days")
    doc.add_heading('Estimated financial impact', level=2)
    doc.add_paragraph(f"Estimated working capital reduction: SAR {wc_reduction:,.0f}")
    doc.add_heading('Action items & recommendations', level=2)
    for item in actions:
        doc.add_paragraph(item, style='List Bullet')
    # Save to bytes
    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

report_bytes = build_docx_report(company, period, revenue, cogs, dso, dio, dpo, target_dso, target_dio, target_dpo, wc_reduction, actions)

st.download_button(label='Download summary report (.docx)', data=report_bytes, file_name=f'CCC_Report_{company.replace(" ","_")}_{period.replace(" ","_")}.docx')

# Also provide CSV/Excel export of the summary table
csv_bytes = summary_table.to_csv(index=False).encode('utf-8')
st.download_button('Download summary CSV', data=csv_bytes, file_name=f'CCC_Summary_{company}.csv', mime='text/csv')

# Final notes
st.markdown('---')
st.info('This tool provides estimates for scenario planning. Benchmarks included are illustrative — replace with your organisation\'s market data for best results.')

# End of app
