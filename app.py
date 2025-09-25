import io
import pandas as pd
import numpy as np
import streamlit as st
from datetime import datetime
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches
from pathlib import Path

st.set_page_config(page_title='Recast Freemium Usage → Sales Deck', layout='wide')

st.title('Recast Freemium Usage → Sales Deck')
st.caption('Upload a freemium usage Excel file → get a Gamma-ready outline + optional PPTX')

mapping_path = Path('action_mapping.csv')
action_map = pd.read_csv(mapping_path)

uploaded = st.file_uploader('Upload usage Excel', type=['xlsx'])

def parse_date_col(s):
    try:
        return pd.to_datetime(s.str.replace(' ', '', regex=False), format='%Y-%m-%d', errors='coerce')
    except Exception:
        return pd.to_datetime(s, errors='coerce')

@st.cache_data(show_spinner=False)
def load_df(file):
    df = pd.read_excel(file, sheet_name=0)
    df.columns = [c.strip().replace('\n', ' ').replace('\r', ' ') for c in df.columns]
    needed = ['Account Name or Email','Name','CSM_Action_Aggregate','Message','Count of Rows','Received_Year~~~Received_Month~~~Received_Day']
    missing = [c for c in needed if c not in df.columns]
    if missing:
        st.warning(f'Missing columns: {missing}. The app will try to proceed, but results may be incomplete.')
    if 'Received_Year~~~Received_Month~~~Received_Day' in df.columns:
        df['date'] = parse_date_col(df['Received_Year~~~Received_Month~~~Received_Day'].astype(str))
    elif 'date' not in df.columns:
        df['date'] = pd.NaT
    return df

def compute_metrics(df):
    total_events = int(df['Count of Rows'].sum())
    unique_users = int(df['Name'].nunique())
    date_min = df['date'].min()
    date_max = df['date'].max()
    daily = df.groupby('date')['Count of Rows'].sum().reset_index().sort_values('date')
    top_actions = df.groupby('CSM_Action_Aggregate')['Count of Rows'].sum().sort_values(ascending=False).reset_index().rename(columns={'Count of Rows':'Total Uses'})
    top_msgs = df.groupby('Message')['Count of Rows'].sum().sort_values(ascending=False).reset_index().rename(columns={'Count of Rows':'Total Uses'})
    mins_low = total_events * 2
    mins_high = total_events * 5
    hours_low = round(mins_low/60,1)
    hours_high = round(mins_high/60,1)
    joined = df.merge(action_map, how='left', left_on=['CSM_Action_Aggregate','Message'], right_on=['Action_Group','Action_Name'])
    module_counts = joined.groupby('Module')['Count of Rows'].sum().sort_values(ascending=False).reset_index()
    bulkable = joined[joined['Is_Bulkable']==True]['Count of Rows'].sum() if 'Is_Bulkable' in joined.columns else 0
    bulkable = int(bulkable) if pd.notnull(bulkable) else 0
    return {'total_events': total_events, 'unique_users': unique_users, 'date_min': date_min, 'date_max': date_max, 'daily': daily, 'top_actions': top_actions, 'top_msgs': top_msgs, 'hours_low': hours_low, 'hours_high': hours_high, 'module_counts': module_counts, 'bulkable_actions': bulkable, 'joined': joined}

def gamma_outline(metrics):
    dm = metrics['date_min'].date() if pd.notnull(metrics['date_min']) else 'N/A'
    dM = metrics['date_max'].date() if pd.notnull(metrics['date_max']) else 'N/A'
    top_msgs = metrics['top_msgs'].head(10)
    lines = []
    lines.append('# Freemium Usage → Enterprise Value')
    lines.append(f'**Date range:** {dm} → {dM}')
    lines.append(f"**Total actions:** {metrics['total_events']} | **Operators:** {metrics['unique_users']} | **Estimated time saved:** ~{metrics['hours_low']}–{metrics['hours_high']} hours")
    lines.append('')
    lines.append('## Usage Snapshot')
    lines.append('- Top workflows seen: ' + ', '.join(top_msgs['Message'].head(5).tolist()))
    lines.append(f"- Bulkable actions detected: ~{metrics['bulkable_actions']} (ideal for Enterprise multi-select/scheduling/RBAC)")
    lines.append('')
    lines.append('## Activity Patterns')
    lines.append('- Daily activity shows recurring usage across weeks/months (not a one-off trial).')
    lines.append('')
    lines.append('## What Enterprise Unlocks (based on your patterns)')
    lines.append('- Bulk & multi-select at scale (hundreds/thousands of devices)')
    lines.append('- Scheduling & reusable workflows')
    lines.append('- RBAC/approvals for safe delegation to the Help Desk')
    lines.append('- Audit trails & success/failure reporting for hygiene SLAs')
    lines.append('')
    lines.append('## Add‑Ons That Fit Your Usage')
    lines.append('- **Patching (Application Manager):** automate third‑party updates, ringed rollouts, pre/post scripts, rollout reporting')
    lines.append('- **Endpoint Insights:** deep inventory & relationships, coverage gaps (BitLocker, LAPS), exec‑ready dashboards, click‑to‑remediate')
    lines.append('- **Privilege Manager:** just‑in‑time elevation with approvals and auditability')
    lines.append('')
    lines.append('## Next Steps')
    lines.append('- Prioritize Enterprise upgrade to scale the workflows your team already relies on')
    lines.append('- Add Patching to automate the update cycles you already run')
    lines.append('- Enable Endpoint Insights to turn checks into visibility and action')
    lines.append('- Adopt Privilege Manager to keep speed while reducing permanent admin risk')
    return '\n'.join(lines)

def to_pptx(metrics):
    prs = Presentation()
    title_slide_layout = prs.slide_layouts[0]
    content_layout = prs.slide_layouts[1]
    title_only_layout = prs.slide_layouts[5]

    slide = prs.slides.add_slide(title_slide_layout)
    slide.shapes.title.text = 'Freemium Usage → Enterprise Value'
    dm = metrics['date_min'].date() if pd.notnull(metrics['date_min']) else 'N/A'
    dM = metrics['date_max'].date() if pd.notnull(metrics['date_max']) else 'N/A'
    slide.placeholders[1].text = f'Usage snapshot: {dm} to {dM}'

    slide = prs.slides.add_slide(content_layout)
    slide.shapes.title.text = 'Usage Snapshot (Freemium)'
    tf = slide.placeholders[1].text_frame
    tf.clear()
    bullet_lines = [
        f"Total actions: {metrics['total_events']}",
        f"Active operators: {metrics['unique_users']}",
        f"Estimated time saved: ~{metrics['hours_low']}–{metrics['hours_high']} hours",
        f"Bulkable actions detected: ~{metrics['bulkable_actions']}"
    ]
    for i, line in enumerate(bullet_lines):
        p = tf.add_paragraph() if i>0 else tf.paragraphs[0]
        p.text = line
        p.level = 0

    top10 = metrics['top_actions'].head(10)
    slide = prs.slides.add_slide(title_only_layout)
    slide.shapes.title.text = 'Most‑Used Actions'
    rows = min(1 + len(top10), 12)
    table = slide.shapes.add_table(rows, 2, Inches(0.5), Inches(1.5), Inches(9), Inches(4)).table
    table.cell(0,0).text = 'Action'
    table.cell(0,1).text = 'Total Uses'
    for idx, row in enumerate(top10.itertuples(), start=1):
        table.cell(idx,0).text = str(row.CSM_Action_Aggregate)
        table.cell(idx,1).text = str(int(row._2))

    slide = prs.slides.add_slide(content_layout)
    slide.shapes.title.text = 'Multiply the Value: Enterprise + Add‑Ons'
    tf = slide.placeholders[1].text_frame
    tf.clear()
    bullets = [
        'Upgrade to Enterprise: bulk/multi‑select, scheduling, RBAC/approvals, audit trails.',
        'Patching (Application Manager): automate 3rd‑party updates with rings, pre/post scripts, and rollout reporting.',
        'Endpoint Insights: deep inventory & relationships, security coverage gaps, exec‑ready dashboards, click‑to‑remediate.',
        'Privilege Manager: just‑in‑time elevation with approvals; reduce permanent admin risk.'
    ]
    for i, b in enumerate(bullets):
        p = tf.add_paragraph() if i>0 else tf.paragraphs[0]
        p.text = b
        p.level = 0

    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio.getvalue()

if uploaded is not None:
    df = load_df(uploaded)
    st.success(f'Loaded {len(df)} rows.')
    metrics = compute_metrics(df)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric('Total actions', metrics['total_events'])
    c2.metric('Operators', metrics['unique_users'])
    c3.metric('Time saved (hrs)', f"{metrics['hours_low']}–{metrics['hours_high']}")
    c4.metric('Bulkable actions', metrics['bulkable_actions'])

    st.subheader('Top 10 Action Groups')
    top_actions = metrics['top_actions'].head(10)
    fig1 = plt.figure()
    plt.barh(top_actions['CSM_Action_Aggregate'][::-1], top_actions['Total Uses'][::-1])
    plt.title('Top 10 Actions')
    plt.xlabel('Total Uses')
    st.pyplot(fig1)

    st.subheader('Daily Activity')
    fig2 = plt.figure()
    d = metrics['daily']
    plt.plot(d['date'], d['Count of Rows'])
    plt.title('Daily Activity Over Time')
    plt.xlabel('Date')
    plt.ylabel('Event Count')
    st.pyplot(fig2)

    st.subheader('Gamma‑ready Outline')
    outline = gamma_outline(metrics)
    st.code(outline, language='markdown')
    st.download_button('Download outline (.md)', data=outline.encode('utf-8'), file_name='freemium_outline.md')

    ppt_bytes = to_pptx(metrics)
    st.download_button('Download PowerPoint (.pptx)', data=ppt_bytes, file_name='Freemium_Usage_AutoDeck.pptx', mime='application/vnd.openxmlformats-officedocument.presentationml.presentation')
else:
    st.info('Upload a usage Excel file to begin.')