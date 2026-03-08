import streamlit as st
import pandas as pd
from datetime import datetime
import io
import urllib.parse

# Setup basic config
st.set_page_config(page_title="Shiftwise Tracker", page_icon="🏭", layout="wide", initial_sidebar_state="collapsed")

# 1. Custom CSS for "Industrial Dashboard"
def inject_custom_css():
    st.markdown(f"""
    <style>
    :root {{
        --bg-deep: #0D1B2A;
        --card-navy: #1B263B;
        --accent-slate: #415A77;
        --text-cloud: #E0E1DD;
        --success-emerald: #10B981;
        --error-rose: #F43F5E;
    }}

    .stApp {{
        background-color: var(--bg-deep);
        color: var(--text-cloud);
        font-family: 'Inter', -apple-system, sans-serif;
    }}

    /* Header Styling */
    .command-header {{
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 1rem 2rem;
        background: var(--card-navy);
        border-bottom: 2px solid var(--accent-slate);
        margin: -4rem -4rem 2rem -4rem;
    }}
    .status-badge {{
        background: var(--accent-slate);
        padding: 4px 12px;
        border-radius: 20px;
        font-size: 0.85rem;
        font-weight: 600;
        border: 1px solid rgba(255,255,255,0.1);
    }}

    /* KPI Ribbon */
    .kpi-container {{
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 15px;
        margin-bottom: 2rem;
    }}
    @media (max-width: 768px) {{
        .kpi-container {{
            grid-template-columns: repeat(2, 1fr);
        }}
    }}
    .kpi-card {{
        background: var(--card-navy);
        padding: 1.25rem;
        border-radius: 12px;
        border-left: 4px solid var(--accent-slate);
        box-shadow: 0 4px 6px rgba(0,0,0,0.2);
    }}
    .kpi-label {{
        color: var(--accent-slate);
        font-size: 0.75rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }}
    .kpi-value {{
        font-size: 1.5rem;
        font-weight: 700;
        margin-top: 4px;
    }}

    /* Navigation Cards */
    .nav-card {{
        background: var(--card-navy);
        padding: 2rem;
        border-radius: 20px;
        border: 1px solid rgba(255,255,255,0.05);
        transition: all 0.3s ease;
        cursor: pointer;
        text-align: center;
        height: 100%;
        display: flex;
        flex-direction: column;
        justify-content: center;
        align-items: center;
    }}
    .nav-card:hover {{
        border-color: var(--accent-slate);
        box-shadow: 0 0 20px rgba(65, 90, 119, 0.4);
        transform: translateY(-5px);
    }}
    .nav-icon {{
        font-size: 3rem;
        margin-bottom: 1rem;
    }}
    .nav-title {{
        font-size: 1.5rem;
        font-weight: 700;
        margin-bottom: 0.5rem;
    }}
    .nav-subtext {{
        color: #94A3B8;
        font-size: 0.9rem;
    }}

    /* Touch-friendly Buttons */
    .stButton>button {{
        height: 48px !important;
        background-color: var(--accent-slate) !important;
        color: white !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
        border: none !important;
        width: 100%;
        transition: all 0.2s;
    }}
    .stButton>button:hover {{
        background-color: #517195 !important;
        box-shadow: 0 4px 12px rgba(65, 90, 119, 0.3);
    }}

    /* Clickable Card Support */
    .card-btn button {{
        position: absolute;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        opacity: 0;
        cursor: pointer;
        z-index: 10;
    }}
    .nav-card-wrapper {{
        position: relative;
        height: 100%;
    }}

    /* Target Highlight Card */
    .target-power-card {{
        background: linear-gradient(135deg, var(--card-navy) 0%, #1e293b 100%);
        padding: 20px;
        border-radius: 15px;
        border: 2px solid var(--accent-slate);
        text-align: center;
        margin-bottom: 20px;
        box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.4);
    }}
    .target-power-value {{
        font-size: 3rem;
        font-weight: 800;
        color: #60A5FA;
        text-shadow: 0 0 20px rgba(96, 165, 250, 0.3);
    }}
    </style>
    """, unsafe_allow_html=True)

# 2. State Management & Data Generation
if 'production_data' not in st.session_state:
    st.session_state['production_data'] = []

@st.cache_data
def get_base_plan():
    # Attempt to load from test_plan.xlsx, or fallback to dummy
    try:
        df = pd.read_excel('test_plan.xlsx')
        if 'Line Name' in df.columns:
            return df
    except Exception:
        pass
    # Fallback dummy plan
    return pd.DataFrame({
        'Line Name': ['ARJUN-1', 'ARJUN-2', 'AUTOLINE', 'MIBA'],
        'Part Number': ['P1', 'P2', 'P3', 'P4'],
        'Total Plan Qty': [1200, 1050, 1000, 750]
    })

import re

# natural sort key helper
def natural_sort_key(s):
    return [int(text) if text.isdigit() else text.lower() for text in re.split('([0-9]+)', s)]

plan_df = get_base_plan()
if not plan_df.empty:
    lines = sorted(plan_df['Line Name'].unique().tolist(), key=natural_sort_key)
else:
    lines = ["Line 1", "Line 2"]
shifts = ['Shift 1', 'Shift 2', 'Shift 3']
downtime_reasons = ["None", "Mechanical", "Electrical", "Manpower", "Material", "Other"]

# Load Cycle Time Logic from core framework
try:
    from app import get_line_rate, get_shift_capacities
except ImportError:
    # Fallback in case they get separated
    def get_line_rate(name): return 10
    def get_shift_capacities(name): return [470, 470, 380]

# Create a combined internal structure if empty
if 'shift_records' not in st.session_state:
    import random
    records = []
    for line in lines:
        caps = get_shift_capacities(line)
        for s_idx, shift in enumerate(shifts):
            planned = 0
            
            row = plan_df[plan_df['Line Name'] == line]
            if not row.empty:
                if f'Shift {s_idx+1} Plan' in plan_df.columns:
                    planned = int(row[f'Shift {s_idx+1} Plan'].sum())
                elif 'Total Plan Qty' in plan_df.columns:
                    total_plan = float(row['Total Plan Qty'].sum())
                    if caps[s_idx] > 0:
                        planned = int(total_plan / sum([1 for c in caps if c > 0]))
                    else:
                        planned = 0
            
            # --- DUMMY DATA GENERATION FOR TESTING ---
            if planned > 0:
                actual = random.randint(int(planned * 0.7), planned)
                dt = random.randint(0, 45) if actual < planned else 0
                dt_reason = random.choice(["Mechanical", "Electrical", "Manpower"]) if dt > 0 else "None"
                status = "Submitted"
            else:
                actual = 0
                dt = 0
                dt_reason = "None"
                status = "Pending"
            
            # Insert records for UI rendering
            records.append({
                "Date": datetime.now().strftime("%Y-%m-%d"),
                "Line Name": line,
                "Shift": shift,
                "Planned Qty": planned,
                "Actual Qty": actual,
                "Downtime (mins)": dt,
                "Downtime Reason": dt_reason,
                "Remarks": "", # New field
                "Status": status,
                "Shift Cap (mins)": caps[s_idx]
            })
    
    df_rec = pd.DataFrame(records)
    if df_rec.empty:
        df_rec = pd.DataFrame(columns=[
            "Date", "Line Name", "Shift", "Planned Qty", "Actual Qty", 
            "Downtime (mins)", "Downtime Reason", "Remarks", "Status", "Shift Cap (mins)"
        ])
    st.session_state['shift_records'] = df_rec

# Helper function incorporating Cycle Time
def calculate_metrics(_planned, _actual, _downtime, line_name, shift_mins=480):
    loss = _planned - _actual
    efficiency = (_actual / _planned * 100) if _planned > 0 else 0
    time_loss_pct = (_downtime / shift_mins * 100) if shift_mins > 0 else 0
    
    # Calculate exact quantity lost based on cycle rate (parts per minute)
    rate = get_line_rate(line_name)
    qty_loss = int(_downtime * rate)
    
    return loss, efficiency, time_loss_pct, qty_loss

# --- NAVIGATION & PAGE ROUTING ---
if 'current_page' not in st.session_state:
    st.session_state['current_page'] = 'Home'

def main():
    inject_custom_css()
    df_records = st.session_state['shift_records']
    
    # 1. Header with Live Status
    st.markdown(f"""
    <div class="command-header">
        <h2 style="margin:0;">Shiftwise Command Center</h2>
        <div style="display: flex; align-items: center; gap: 10px;">
            <div class="status-badge">
                📡 Live Shift Status: Shift 1 | Line: Arjun-4
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # 2. Smart Banners...

    # 2. Smart Banners (Placeholder for >20% Loss Alert)
    # Check if any line has >20% production loss
    loss_alert = False
    for _, row in df_records.iterrows():
        if row['Planned Qty'] > 0:
            loss_pct = ((row['Planned Qty'] - row['Actual Qty']) / row['Planned Qty']) * 100
            if loss_pct > 20:
                loss_alert = True
                break
    
    if loss_alert:
        st.error("⚠️ CRITICAL ALERT: High production loss (>20%) detected in one or more lines. Please review downtime reasons.")

    # 3. KPI Ribbon (4 Metrics)
    total_plan = df_records['Planned Qty'].sum()
    total_actual = df_records['Actual Qty'].sum()
    total_dt = df_records['Downtime (mins)'].sum()
    eff = (total_actual / total_plan * 100) if total_plan > 0 else 0
    
    st.markdown(f"""
    <div class="kpi-container">
        <div class="kpi-card">
            <div class="kpi-label">Total Target</div>
            <div class="kpi-value">{int(total_plan):,}</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Actual Yield</div>
            <div class="kpi-value">{int(total_actual):,}</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Efficiency %</div>
            <div class="kpi-value">{eff:.1f}%</div>
        </div>
        <div class="kpi-card" style="border-left-color: var(--error-rose);">
            <div class="kpi-label">Critical Downtime</div>
            <div class="kpi-value">{int(total_dt)}m</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # 4. Navigation Cards or Sub-Pages
    if st.session_state['current_page'] == 'Home':
        st.markdown("### 🛰️ System Portal")
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("""
            <div class="nav-card-wrapper">
                <div class="nav-card">
                    <div class="nav-icon">📈</div>
                    <div class="nav-title">Shiftwise Tracker</div>
                    <div class="nav-subtext">Real-time production logging & downtime analysis for shift managers.</div>
                    <div class="card-btn">
            """, unsafe_allow_html=True)
            if st.button("Enter Tracker", key="btn_tracker"):
                st.session_state['current_page'] = 'Tracker'
                st.rerun()
            st.markdown("</div></div></div>", unsafe_allow_html=True)
                
        with col2:
            st.markdown("""
            <div class="nav-card-wrapper">
                <div class="nav-card">
                    <div class="nav-icon">📅</div>
                    <div class="nav-title">Production Planner</div>
                    <div class="nav-subtext">Waterfall-logic scheduling & capacity management for planning teams.</div>
                    <div class="card-btn">
            """, unsafe_allow_html=True)
            if st.button("Enter Planner", key="btn_planner"):
                st.session_state['current_page'] = 'Planner'
                st.rerun()
            st.markdown("</div></div></div>", unsafe_allow_html=True)
        
        st.divider()
        # Recent Logs / Audit Trail (Small Preview)
        with st.expander("🕒 Recent Production Logs (Last 5 Entries)", expanded=True):
            st.dataframe(
                df_records.tail(5),
                column_config={
                    "Date": None,
                    "Planned Qty": st.column_config.NumberColumn("Target", format="%d"),
                    "Actual Qty": st.column_config.NumberColumn("Actual", format="%d"),
                },
                hide_index=True,
                use_container_width=True
            )

    elif st.session_state['current_page'] == 'Tracker':
        if st.button("⬅ Back to Portal"):
            st.session_state['current_page'] = 'Home'
            st.rerun()
            
        st.divider()
        render_tracker_view(df_records)
        
    elif st.session_state['current_page'] == 'Planner':
        if st.button("⬅ Back to Portal"):
            st.session_state['current_page'] = 'Home'
            st.rerun()
        st.info("Directing to Production Planner engine... (Placeholder for integrated logic)")
        # In a real app, we would import app.py's logic or show it here.
        st.markdown("#### Waterfall Logic Capacity Management")
        st.warning("Note: Full Planner logic is hosted in `app.py`. Integration pending.")

def render_tracker_view(df_records):
    tab_entry, tab_insights, tab_reports = st.tabs(["📝 Entry", "📊 Insights", "📑 Reports"])
    
    with tab_entry:
        st.markdown("### ⚡ Quick Update")
        
        # 1. Selection Row (Shift first, then Line)
        col_e_shift, col_e_line = st.columns(2)
        with col_e_shift:
             qe_shift = st.selectbox("Select Shift", shifts, key="qe_shift")
        with col_e_line:
             qe_line = st.selectbox("Select Line", lines, key="qe_line")
        
        mask = (df_records['Line Name'] == qe_line) & (df_records['Shift'] == qe_shift)
        rec = df_records[mask].iloc[0] if not df_records[mask].empty else None
        
        if rec is not None:
            # 2. Target Highlighting Power Card
            st.markdown(f"""
            <div class="target-power-card">
                <div class="kpi-label" style="color: #94A3B8; margin-bottom: 5px;">Production Target for {qe_line}</div>
                <div class="target-power-value">{int(rec['Planned Qty']):,}</div>
                <div style="color: #64748B; font-size: 0.8rem; margin-top: 5px;">SHIFT: {qe_shift}</div>
            </div>
            """, unsafe_allow_html=True)

            # 3. Entry Row
            col_in1, col_in2 = st.columns(2)
            with col_in1:
                in_actual = st.number_input("Actual Production Qty", min_value=0, value=int(rec['Actual Qty']), key="in_actual")
            with col_in2:
                in_reason = st.selectbox("Downtime Reason", downtime_reasons, index=downtime_reasons.index(rec['Downtime Reason']) if rec['Downtime Reason'] in downtime_reasons else 0)
            
            # --- AUTOMATED DOWNTIME CALCULATION ---
            rate = get_line_rate(qe_line)
            in_downtime = (rec['Planned Qty'] - in_actual) / rate if (rate > 0 and in_actual < rec['Planned Qty']) else 0

            in_remarks = st.text_input("Additional Remarks (Optional)", value=rec['Remarks'])

            # 4. Validation logic for >15 mins
            if st.button("Save & Submit Entry", use_container_width=True):
                # RULE: If downtime >15 mins, Reason cannot be "None"
                if in_downtime > 15 and in_reason == "None":
                    st.error(f"❌ **Action Required**: Downtime is high ({int(in_downtime)}m). Please specify a valid Downtime Reason (not 'None') before saving.")
                else:
                    idx = df_records[mask].index[0]
                    df_records.at[idx, 'Actual Qty'] = in_actual
                    df_records.at[idx, 'Downtime (mins)'] = in_downtime
                    df_records.at[idx, 'Downtime Reason'] = in_reason
                    df_records.at[idx, 'Remarks'] = in_remarks
                    df_records.at[idx, 'Status'] = "Submitted"
                    st.session_state['shift_records'] = df_records
                    st.toast(f"✅ Successfully submitted entry for {qe_line}")
                    st.rerun()
        
        st.divider()
        st.markdown("#### Detailed Status Cards")
        # Grid for cards
        grid_cols = st.columns(2)
        for i, (idx, row) in enumerate(df_records.iterrows()):
            if row['Planned Qty'] > 0:
                with grid_cols[i % 2]:
                    status_col = "#10B981" if row['Actual Qty'] >= row['Planned Qty'] else "#F43F5E"
                    st.markdown(f"""
                    <div style="background: var(--card-navy); border-radius: 10px; padding: 15px; margin-bottom: 15px; border-left: 5px solid {status_col}; border: 1px solid rgba(255,255,255,0.05);">
                        <div style="display: flex; justify-content: space-between;">
                            <span style="font-weight: 700;">{row['Line Name']} <small style="color: var(--accent-slate);">({row['Shift']})</small></span>
                            <span style="font-weight: 800;">{int(row['Actual Qty'])} / {int(row['Planned Qty'])}</span>
                        </div>
                        <div style="margin-top: 8px; font-size: 0.85rem; color: #94A3B8;">
                            { f"🔻 DT: {int(row['Downtime (mins)'])}m | {row['Downtime Reason']}" if row['Downtime (mins)'] > 0 else "✅ On Target" }
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

    with tab_insights:
        st.markdown("### Performance Analytics")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Achievement by Shift**")
            ach_df = df_records.groupby('Shift')[['Planned Qty', 'Actual Qty']].sum()
            st.bar_chart(ach_df, height=300)
        with c2:
            st.markdown("**Downtime Heatmap**")
            dt_pareto = df_records[df_records['Downtime (mins)'] > 0].groupby('Downtime Reason')['Downtime (mins)'].sum()
            if not dt_pareto.empty:
                st.bar_chart(dt_pareto, height=300)
            else:
                st.info("Zero downtime recorded.")

    with tab_reports:
        st.markdown("### 📊 Shift Summary Reports")
        
        # 1. High Downtime Audit (>60m)
        dt_60 = df_records[df_records['Downtime (mins)'] >= 60]
        if not dt_60.empty:
            st.warning(f"🚨 **High Downtime Audit**: {len(dt_60)} cases detected (>60m)")
            st.dataframe(dt_60[['Line Name', 'Shift', 'Actual Qty', 'Downtime (mins)', 'Downtime Reason']], use_container_width=True, hide_index=True)
        else:
            st.success("✅ No downtime cases exceeding 60 minutes reported.")

        st.divider()
        
        # 2. Shiftwise Summaries
        for s in shifts:
            s_data = df_records[df_records['Shift'] == s]
            s_plan = s_data['Planned Qty'].sum()
            s_act = s_data['Actual Qty'].sum()
            s_eff = (s_act / s_plan * 100) if s_plan > 0 else 0
            
            with st.expander(f"📌 {s} Summary Report", expanded=(s == 'Shift 1')):
                c1, c2, c3 = st.columns(3)
                c1.metric("Plan Qty", f"{int(s_plan):,}")
                c2.metric("Actual Qty", f"{int(s_act):,}")
                c3.metric("Efficiency", f"{s_eff:.1f}%")
                
                # Downtime reasons for this shift
                s_dt = s_data[s_data['Downtime (mins)'] > 0].groupby('Downtime Reason')['Downtime (mins)'].sum()
                if not s_dt.empty:
                    st.markdown("**Downtime Reasons (Minutes):**")
                    st.bar_chart(s_dt, height=150)
                else:
                    st.info("No downtime for this shift.")

            # 3. Special Logic for Shift 3: End Total
            if s == 'Shift 3':
                st.markdown("---")
                st.markdown("### 🏁 End-of-Day Grand Total (All Shifts)")
                t_plan = df_records['Planned Qty'].sum()
                t_act = df_records['Actual Qty'].sum()
                t_eff = (t_act / t_plan * 100) if t_plan > 0 else 0
                t_dt = df_records['Downtime (mins)'].sum()
                
                col_t1, col_t2, col_t3, col_t4 = st.columns(4)
                col_t1.metric("Total Plan", f"{int(t_plan):,}")
                col_t2.metric("Total Actual", f"{int(t_act):,}")
                col_t3.metric("Overall Eff", f"{t_eff:.1f}%")
                col_t4.metric("Total DT", f"{int(t_dt)}m")

        st.divider()
        st.markdown("### 📥 Export & Share")
        
        # Real Excel Export
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df_records.to_excel(writer, index=False, sheet_name='ShiftReport')
        
        st.download_button(
            label="Download Detailed Excel Report (.xlsx)",
            data=buffer.getvalue(),
            file_name=f"Shiftwise_Command_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.divider()
        # WhatsApp Share logic
        raw_msg = f"🏭 *Shiftwise Command Report Summary*\nTotal Plan: {int(t_plan)} | Yield: {int(t_act)}\nEff: {t_eff:.1f}% | DT: {int(t_dt)}m"
        encoded_msg = urllib.parse.quote(raw_msg)
        wa_link = f"https://wa.me/?text={encoded_msg}"
        
        st.markdown(f"""
        <a href="{wa_link}" target="_blank" style="text-decoration: none;">
            <button style="width: 100%; height: 48px; background-color: #25D366; color: white; border: none; border-radius: 10px; font-weight: bold; cursor: pointer;">
                 Share Final Summary to WhatsApp 📱
            </button>
        </a>
        """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()
