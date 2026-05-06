import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import numpy as np
import io
from plotly.subplots import make_subplots

st.set_page_config(page_title="Sales Dashboard", layout="wide", page_icon="📊")

st.markdown("""
<style>
body, .stApp { background-color: #f0f2f6; }
.metric-card {
    background: white; border-radius: 10px; padding: 16px 20px 10px 20px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.10); margin-bottom: 4px;
}
.metric-label { font-size: 13px; color: #666; font-weight: 600; margin-bottom: 2px; }
.metric-value { font-size: 26px; font-weight: 800; color: #111; line-height: 1.1; }
.metric-delta-pos { font-size: 13px; color: #27ae60; font-weight: 700; }
.metric-delta-neg { font-size: 13px; color: #e74c3c; font-weight: 700; }
.section-title { font-size: 15px; font-weight: 700; color: #222; margin-bottom: 6px; margin-top: 2px; }
.setup-card {
    background: white; border-radius: 12px; padding: 32px 36px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.10); margin-bottom: 16px;
}
.top5-table { width: 100%; font-size: 12px; border-collapse: collapse; }
.top5-table th { background: #f7f7f7; padding: 5px 8px; text-align: left; color: #555; font-weight: 600; border-bottom: 1px solid #eee; }
.top5-table td { padding: 5px 8px; border-bottom: 1px solid #f0f0f0; color: #333; }
.top5-table tr:last-child td { border-bottom: none; }
.insight-card {
    border-radius: 8px; padding: 10px 14px; margin-bottom: 6px;
    display: flex; align-items: center; gap: 10px; font-size: 12px;
}
.insight-best { background: #eafaf1; border-left: 4px solid #27ae60; }
.insight-worst { background: #fdf2f2; border-left: 4px solid #e74c3c; }
.insight-icon { font-size: 18px; }
.insight-label { color: #888; font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; }
.insight-val { font-size: 14px; font-weight: 800; color: #111; }
.margin-badge {
    display: inline-block; padding: 2px 8px; border-radius: 12px;
    font-size: 11px; font-weight: 700;
}
.margin-good { background: #eafaf1; color: #27ae60; }
.margin-warn { background: #fef9e7; color: #e67e22; }
.margin-bad  { background: #fdf2f2; color: #e74c3c; }
</style>
""", unsafe_allow_html=True)

# ── Session State Init ────────────────────────────────────────────────────────
if 'step' not in st.session_state:
    st.session_state.step = 1
if 'df_all' not in st.session_state:
    st.session_state.df_all = None
if 'col_map' not in st.session_state:
    st.session_state.col_map = {}

# ══════════════════════════════════════════════════════════════════════════════
# STEP 1 — Upload File
# ══════════════════════════════════════════════════════════════════════════════
if st.session_state.step == 1:
    st.markdown("""
    <div style="text-align:center; padding: 40px 0 20px 0;">
      <div style="font-size:48px;">📊</div>
      <div style="font-size:32px; font-weight:900; color:#1a1a2e;">Sales Dashboard</div>
      <div style="font-size:15px; color:#888; margin-top:8px;">Upload file Excel kamu untuk memulai</div>
    </div>
    """, unsafe_allow_html=True)

    col = st.columns([1, 2, 1])[1]
    with col:
        st.markdown('<div class="setup-card">', unsafe_allow_html=True)
        st.markdown('### 📂 Step 1 — Upload File Excel')
        st.markdown('Semua format `.xlsx` didukung. File boleh memiliki banyak sheet.')
        uploaded = st.file_uploader("", type=["xlsx"], label_visibility="collapsed")

        if uploaded:
            try:
                xl = pd.ExcelFile(uploaded)
                sheets = xl.sheet_names
                st.success(f"✅ File berhasil dibaca! Ditemukan **{len(sheets)} sheet**.")

                st.markdown("#### 📋 Pilih Sheet yang akan dijadikan Dashboard:")
                sel_sheet = st.selectbox("", sheets, label_visibility="collapsed")

                st.markdown(f"**Preview sheet '{sel_sheet}':**")
                df_preview = pd.read_excel(uploaded, sheet_name=sel_sheet, nrows=3)
                st.dataframe(df_preview, use_container_width=True)

                if st.button("➡️ Lanjut ke Mapping Kolom", use_container_width=True, type="primary"):
                    df_raw = pd.read_excel(uploaded, sheet_name=sel_sheet)
                    st.session_state.df_raw = df_raw
                    st.session_state.step = 2
                    st.rerun()
            except Exception as e:
                st.error(f"❌ Gagal membaca file: {e}")
        st.markdown('</div>', unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# STEP 2 — Mapping Kolom
# ══════════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 2:
    df_raw = st.session_state.df_raw
    cols = ['(tidak dipakai)'] + list(df_raw.columns)

    st.markdown("""
    <div style="text-align:center; padding: 30px 0 16px 0;">
      <div style="font-size:32px; font-weight:900; color:#1a1a2e;">📊 Sales Dashboard</div>
      <div style="font-size:15px; color:#888; margin-top:4px;">Petakan kolom dari data kamu</div>
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3 = st.columns([1, 3, 1])
    with c2:
        st.markdown('<div class="setup-card">', unsafe_allow_html=True)
        st.markdown("### 🗂️ Step 2 — Mapping Kolom")
        st.markdown("Pilih kolom dari data kamu yang sesuai dengan setiap field. Kolom bertanda * wajib diisi.")

        st.markdown("---")
        st.markdown("**📅 Kolom Waktu**")
        r1, r2 = st.columns(2)
        with r1:
            c_date = st.selectbox("Tanggal Order *", cols, index=cols.index('Order Date') if 'Order Date' in cols else 0)
        with r2:
            c_year = st.selectbox("Tahun Order (opsional — otomatis dari tanggal jika kosong)", cols)

        st.markdown("**💰 Kolom Nilai**")
        r1, r2, r3 = st.columns(3)
        with r1:
            c_sales = st.selectbox("Net Sales *", cols, index=cols.index('Net Sales') if 'Net Sales' in cols else 0)
        with r2:
            c_profit = st.selectbox("Gross Profit *", cols, index=cols.index('Gross Profit') if 'Gross Profit' in cols else 0)
        with r3:
            c_qty = st.selectbox("Quantity *", cols, index=cols.index('Order Quantity') if 'Order Quantity' in cols else 0)

        st.markdown("**🏷️ Kolom Dimensi**")
        st.markdown('<div style="font-size:12px;color:#888;margin-bottom:6px;">Kolom bertanda * digunakan di dalam dashboard (wajib). Kolom lain hanya sebagai filter (opsional).</div>', unsafe_allow_html=True)
        r1, r2, r3 = st.columns(3)
        with r1:
            c_cat = st.selectbox("Product Category *", cols, index=cols.index('Product Category') if 'Product Category' in cols else 0)
        with r2:
            c_prod = st.selectbox("Product Name *", cols, index=cols.index('Product Name') if 'Product Name' in cols else 0)
        with r3:
            c_city = st.selectbox("Kota / Lokasi (opsional)", cols, index=cols.index('City') if 'City' in cols else 0)

        r1, r2, r3 = st.columns(3)
        with r1:
            c_cust = st.selectbox("Customer Type (opsional)", cols, index=cols.index('Customer Type') if 'Customer Type' in cols else 0)
        with r2:
            c_container = st.selectbox("Product Container (opsional)", cols, index=cols.index('Product Container') if 'Product Container' in cols else 0)
        with r3:
            c_priority = st.selectbox("Order Priority (opsional)", cols, index=cols.index('Order Priority') if 'Order Priority' in cols else 0)

        st.markdown("**💸 Kolom Diskon & Harga (untuk Discount & Pricing Dashboard, semua opsional)**")
        r1, r2, r3 = st.columns(3)
        with r1:
            c_disc_pct = st.selectbox("Discount % (opsional)", cols, index=cols.index('Discount %') if 'Discount %' in cols else 0)
        with r2:
            c_total_disc = st.selectbox("Total Diskon (opsional)", cols, index=cols.index('Total Diskon') if 'Total Diskon' in cols else 0)
        with r3:
            c_profit_before = st.selectbox("Profit Before Discount (opsional)", cols, index=cols.index('Profit (Before Discount)') if 'Profit (Before Discount)' in cols else 0)

        st.markdown("**🚚 Kolom Shipping (untuk Fulfillment Dashboard, semua opsional)**")
        r1, r2, r3 = st.columns(3)
        with r1:
            c_shipmode = st.selectbox("Ship Mode (opsional)", cols, index=cols.index('Ship Mode') if 'Ship Mode' in cols else 0)
        with r2:
            c_shipdate = st.selectbox("Ship Date (opsional)", cols, index=cols.index('Ship Date') if 'Ship Date' in cols else 0)
        with r3:
            c_shiptime = st.selectbox("Shipping Time (opsional)", cols, index=cols.index('Shipping Time') if 'Shipping Time' in cols else 0)

        st.markdown("---")
        b1, b2 = st.columns(2)
        with b1:
            if st.button("⬅️ Kembali", use_container_width=True):
                st.session_state.step = 1
                st.rerun()
        with b2:
            if st.button("🚀 Buat Dashboard!", use_container_width=True, type="primary"):
                required = {'Tanggal Order': c_date, 'Net Sales': c_sales, 'Gross Profit': c_profit, 'Quantity': c_qty}
                missing = [k for k, v in required.items() if v == '(tidak dipakai)']
                if missing:
                    st.error(f"❌ Kolom wajib belum dipilih: {', '.join(missing)}")
                else:
                    df = df_raw.copy()
                    df['__date__']    = pd.to_datetime(df[c_date], errors='coerce')
                    df['__month__']   = df['__date__'].dt.month
                    df['__year__'] = pd.to_numeric(df[c_year], errors='coerce').fillna(df['__date__'].dt.year).astype(int) if c_year != '(tidak dipakai)' else df['__date__'].dt.year.astype(int)
                    df['__sales__']   = pd.to_numeric(df[c_sales], errors='coerce').fillna(0)
                    df['__profit__']  = pd.to_numeric(df[c_profit], errors='coerce').fillna(0)
                    df['__qty__']     = pd.to_numeric(df[c_qty], errors='coerce').fillna(0)
                    for src, dst in [
                        (c_cat,'__category__'), (c_prod,'__product__'),
                        (c_city,'__city__'), (c_cust,'__customer__'),
                        (c_container,'__container__'), (c_priority,'__priority__')
                    ]:
                        df[dst] = df[src].astype(str) if src != '(tidak dipakai)' else 'N/A'
                    df['__shipmode__']  = df[c_shipmode].astype(str) if c_shipmode != '(tidak dipakai)' else 'N/A'
                    df['__shipdate__']  = pd.to_datetime(df[c_shipdate], errors='coerce') if c_shipdate != '(tidak dipakai)' else pd.NaT
                    df['__shiptime__']  = pd.to_numeric(df[c_shiptime], errors='coerce').fillna(0) if c_shiptime != '(tidak dipakai)' else 0
                    df['__disc_pct__']      = pd.to_numeric(df[c_disc_pct], errors='coerce').fillna(0) if c_disc_pct != '(tidak dipakai)' else 0
                    df['__total_disc__']    = pd.to_numeric(df[c_total_disc], errors='coerce').fillna(0) if c_total_disc != '(tidak dipakai)' else 0
                    df['__profit_before__'] = pd.to_numeric(df[c_profit_before], errors='coerce').fillna(0) if c_profit_before != '(tidak dipakai)' else 0
                    st.session_state.df_all = df
                    st.session_state.col_map = {
                        'category': c_cat, 'product': c_prod, 'city': c_city,
                        'customer': c_cust, 'container': c_container, 'priority': c_priority,
                        'shipmode': c_shipmode, 'shipdate': c_shipdate, 'shiptime': c_shiptime,
                        'disc_pct': c_disc_pct, 'total_disc': c_total_disc, 'profit_before': c_profit_before,
                    }
                    st.session_state.step = 3
                    st.rerun()
        st.markdown('</div>', unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# STEP 3 — Dashboard
# ══════════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 3:
    df_all = st.session_state.df_all

    # ── Sidebar ───────────────────────────────────────────────────────────────
    col_map = st.session_state.get('col_map', {})

    with st.sidebar:
        if st.button("🔄 Ganti Data / Reset", use_container_width=True):
            st.session_state.step = 1
            st.session_state.df_all = None
            st.rerun()

        if st.button("🗑️ Reset Semua Filter", use_container_width=True):
            for k in ['month_range', 'prod_search']:
                if k in st.session_state:
                    del st.session_state[k]
            st.rerun()

        st.markdown("---")
        st.markdown("## 🖥️ DASHBOARD")
        dashboard_choice = st.radio(
            "Pilih tampilan:",
            ["📊 Overview Dashboard", "📂 Category Contribution Dashboard", "🚚 Shipping & Fulfillment Dashboard", "💸 Discount & Pricing Dashboard"],
            label_visibility="collapsed"
        )

        st.markdown("## 🔍 FILTERS")
        years = sorted([int(y) for y in df_all["__year__"].dropna().unique()], reverse=True)
        sel_year = int(st.selectbox("Select Year", years))
        prev_year = sel_year - 1

        st.markdown("#### — PERIOD —")
        month_names = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']

        st.markdown('<div style="font-size:12px;color:#555;font-weight:600;margin-bottom:4px;">Quick Select Quarter:</div>', unsafe_allow_html=True)
        qcols = st.columns(4)
        q_clicked = None
        for i, (qcol, qlabel) in enumerate(zip(qcols, ['Q1','Q2','Q3','Q4'])):
            with qcol:
                if st.button(qlabel, key=f"q{i+1}_btn", use_container_width=True):
                    q_clicked = i + 1

        q_ranges = {1: (1,3), 2: (4,6), 3: (7,9), 4: (10,12)}
        if q_clicked:
            st.session_state['month_range'] = q_ranges[q_clicked]

        default_range = st.session_state.get('month_range', (1, 12))
        sel_month_range = st.select_slider(
            "Month Range",
            options=list(range(1, 13)),
            value=default_range,
            format_func=lambda x: month_names[x-1]
        )
        st.session_state['month_range'] = sel_month_range
        sel_month_start, sel_month_end = sel_month_range

        st.markdown("#### — PRODUCT —")
        all_cats = sorted(df_all['__category__'].unique())
        sel_cat = st.multiselect("Category", all_cats, default=all_cats)

        # Product search — hanya jika product name dipetakan
        if col_map.get('product', '(tidak dipakai)') != '(tidak dipakai)':
            prod_search = st.text_input("🔎 Search Product", value=st.session_state.get('prod_search', ''), placeholder="Ketik nama produk...")
            st.session_state['prod_search'] = prod_search
        else:
            prod_search = ''

        # Container filter — hanya jika dipetakan
        if col_map.get('container', '(tidak dipakai)') != '(tidak dipakai)':
            all_containers = sorted(df_all['__container__'].unique())
            sel_container = st.selectbox("Container", ["All"] + all_containers)
        else:
            sel_container = "All"

        # Priority filter — hanya jika dipetakan
        if col_map.get('priority', '(tidak dipakai)') != '(tidak dipakai)':
            all_priorities = sorted(df_all['__priority__'].unique())
            sel_priority = st.selectbox("Priority", ["All"] + all_priorities)
        else:
            sel_priority = "All"

        # Customer filter — hanya jika dipetakan
        if col_map.get('customer', '(tidak dipakai)') != '(tidak dipakai)':
            st.markdown("#### — CUSTOMER —")
            all_cust = sorted(df_all['__customer__'].unique())
            sel_cust = st.multiselect("Customer Type", all_cust, default=all_cust)
        else:
            sel_cust = []

        # City filter — hanya jika dipetakan
        if col_map.get('city', '(tidak dipakai)') != '(tidak dipakai)':
            st.markdown("#### — LOCATION —")
            all_cities = sorted(df_all['__city__'].unique())
            sel_city = st.multiselect("City", all_cities, default=all_cities)
        else:
            sel_city = []

    # ── Filter ────────────────────────────────────────────────────────────────
    def apply_filters(df, year):
        d = df[df['__year__'] == year].copy()
        d = d[(d['__month__'] >= sel_month_start) & (d['__month__'] <= sel_month_end)]
        if sel_cat:                d = d[d['__category__'].isin(sel_cat)]
        if sel_container != "All": d = d[d['__container__'] == sel_container]
        if sel_priority != "All":  d = d[d['__priority__'] == sel_priority]
        if sel_cust and col_map.get('customer', '(tidak dipakai)') != '(tidak dipakai)':
            d = d[d['__customer__'].isin(sel_cust)]
        if sel_city and col_map.get('city', '(tidak dipakai)') != '(tidak dipakai)':
            d = d[d['__city__'].isin(sel_city)]
        if prod_search.strip():    d = d[d['__product__'].str.contains(prod_search.strip(), case=False, na=False)]
        return d

    df      = apply_filters(df_all, sel_year)
    df_prev = apply_filters(df_all, prev_year)

    # ── Helpers ───────────────────────────────────────────────────────────────
    def delta_pct(curr, prev):
        return (curr - prev) / abs(prev) * 100 if prev != 0 else 0

    def fmt_val(val):
        if val >= 1e9: return f"Rp {val/1e9:,.3f}".replace(',', '.') + " M"
        if val >= 1e6: return f"Rp {val/1e6:,.3f}".replace(',', '.') + " Jt"
        return f"{val:,.0f}"

    def fmt_delta(pct):
        arrow = "▲" if pct >= 0 else "▼"
        cls   = "metric-delta-pos" if pct >= 0 else "metric-delta-neg"
        return f'<span class="{cls}">{arrow} {abs(pct):.1f}% vs. PY</span>'

    def monthly_series(dframe, col):
        return dframe.groupby('__month__')[col].sum().reindex(range(sel_month_start, sel_month_end + 1), fill_value=0)

    def sparkline_fig(curr, prev, label='Sales'):
        all_months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
        months = all_months[sel_month_start-1:sel_month_end]
        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=months, y=prev.values, mode='lines',
            line=dict(color='#cccccc', width=1.5),
            showlegend=False, hoverinfo='skip'
        ))
        custom_tooltips = []
        for i, (cy_val, py_val) in enumerate(zip(curr.values, prev.values)):
            month_name = months[i]
            diff_pct   = ((cy_val - py_val) / py_val * 100) if py_val != 0 else 0
            arrow      = '▲' if diff_pct >= 0 else '▼'
            is_highest = cy_val == curr.max()
            is_lowest  = cy_val == curr.min()
            def _fmt_tip(v, lbl):
                if lbl == 'Quantity': return f"{v:,.0f} unit"
                if lbl == 'Margin %': return f"{v:.2f}%"
                return f"Rp {v:,.0f}"
            hl_label = (f'<br><b>Highest {label}:</b>  {_fmt_tip(cy_val, label)}' if is_highest
                        else (f'<br><b>Lowest {label}:</b>  {_fmt_tip(cy_val, label)}' if is_lowest else ''))
            tip = (
                f"<b>{label} of {month_name}, {sel_year}:</b>  {_fmt_tip(cy_val, label)}<br>"
                f"<b>{label} of {month_name}, {prev_year}:</b>  {_fmt_tip(py_val, label)}<br>"
                f"<b>{label} Differences:</b>  {arrow} {abs(diff_pct):.1f}%"
                f"{hl_label}"
            )
            custom_tooltips.append(tip)
        colors = ['#27ae60' if v == curr.max() else ('#e74c3c' if v == curr.min() else '#2c2c2c') for v in curr.values]
        sizes  = [10 if (v == curr.max() or v == curr.min()) else 5 for v in curr.values]
        fig.add_trace(go.Scatter(
            x=months, y=curr.values,
            mode='lines+markers',
            line=dict(color='#2c2c2c', width=2),
            marker=dict(color=colors, size=sizes),
            showlegend=False,
            hovertemplate='%{customdata}<extra></extra>',
            customdata=custom_tooltips,
            hoverlabel=dict(bgcolor='white', bordercolor='#cccccc', font=dict(size=12, color='#111'))
        ))
        fig.update_layout(
            height=90, margin=dict(l=0, r=0, t=0, b=0),
            plot_bgcolor='white', paper_bgcolor='white',
            xaxis=dict(visible=False), yaxis=dict(visible=False)
        )
        return fig

    def fmt_axis(val):
        if val >= 1e9: return f"Rp {val/1e9:.1f} M"
        if val >= 1e6: return f"Rp {val/1e6:.0f} Jt"
        if val >= 1e3: return f"{val/1e3:.0f} Rb"
        return f"{val:.0f}"

    def bar_chart(monthly_df, col, avg_val, label):
        all_months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
        months = all_months[sel_month_start-1:sel_month_end]
        colors = ['#27ae60' if v >= avg_val else '#e74c3c' for v in monthly_df[col]]
        
        # Custom y-axis tick labels using fmt_axis
        max_val = max(monthly_df[col].max(), avg_val) if monthly_df[col].max() > 0 else 1
        tick_vals = list(np.linspace(0, max_val * 1.1, 5))
        tick_text = [fmt_axis(v) for v in tick_vals]

        # Rich hover tooltip
        hover_tips = [
            f"<b>{all_months[i-1]}</b><br>{label}: {fmt_axis(v)}<br>Avg: {fmt_axis(avg_val)}<br>{'▲' if v >= avg_val else '▼'} {'Above' if v >= avg_val else 'Below'} Average"
            for i, v in zip(monthly_df['__month__'], monthly_df[col])
        ]

        fig = go.Figure()
        fig.add_trace(go.Bar(
            x=monthly_df['__month__'], y=monthly_df[col],
            marker_color=colors, showlegend=False, width=0.6,
            hovertemplate='%{customdata}<extra></extra>',
            customdata=hover_tips,
            hoverlabel=dict(bgcolor='white', bordercolor='#cccccc', font=dict(size=12, color='#111'))
        ))
        fig.add_trace(go.Scatter(
            x=monthly_df['__month__'], y=[avg_val]*12,
            mode='lines', line=dict(color='gray', dash='dash', width=1.5),
            name=f'Avg. {fmt_axis(avg_val)}', showlegend=True,
            hovertemplate=f'Avg {label}: {fmt_axis(avg_val)}<extra></extra>'
        ))
        fig.update_layout(height=190,
            xaxis=dict(tickvals=list(range(sel_month_start, sel_month_end+1)), ticktext=months, tickfont_size=10),
            yaxis=dict(
                tickvals=tick_vals, ticktext=tick_text,
                title=f'<b>{label}</b>', title_font=dict(size=12, color='#111'), tickfont_size=9
            ),
            plot_bgcolor='white', paper_bgcolor='white',
            margin=dict(l=70, r=10, t=5, b=30),
            legend=dict(orientation='h', y=-0.25, font_size=10))
        return fig

    # ── KPI Values ────────────────────────────────────────────────────────────
    total_sales  = df['__sales__'].sum()
    prev_sales   = df_prev['__sales__'].sum()
    total_profit = df['__profit__'].sum()
    prev_profit  = df_prev['__profit__'].sum()
    total_qty    = df['__qty__'].sum()
    prev_qty     = df_prev['__qty__'].sum()
    margin_pct   = (total_profit / total_sales * 100) if total_sales else 0
    prev_margin  = (prev_profit / prev_sales * 100) if prev_sales else 0

    # ── Shared: Export Button helper ─────────────────────────────────────────
    def render_export_button():
        if len(df) > 0:
            export_cols = {c: c.replace('__','').replace('__','') for c in df.columns if c.startswith('__') and c.endswith('__')}
            df_export = df[[c for c in df.columns if c.startswith('__') and c.endswith('__')]].copy()
            df_export.columns = [c.strip('_') for c in df_export.columns]
            buf = io.BytesIO()
            df_export.to_excel(buf, index=False, engine='openpyxl')
            buf.seek(0)
            st.download_button(
                label="📥 Export Data (Excel)",
                data=buf,
                file_name=f"sales_data_{sel_year}_filtered.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    # ── Shared: Sales KPI Cards ───────────────────────────────────────────────
    def render_sales_kpi():
        s_mon  = monthly_series(df, '__sales__');    s_pmon  = monthly_series(df_prev, '__sales__')
        gp_mon = monthly_series(df, '__profit__');   gp_pmon = monthly_series(df_prev, '__profit__')
        q_mon  = monthly_series(df, '__qty__');      q_pmon  = monthly_series(df_prev, '__qty__')

        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f'<div class="metric-card"><div class="metric-label">Total Sales</div><div class="metric-value">{fmt_val(total_sales)}</div>{fmt_delta(delta_pct(total_sales,prev_sales))}</div>', unsafe_allow_html=True)
            st.plotly_chart(sparkline_fig(s_mon, s_pmon, 'Sales'), use_container_width=True, config={'displayModeBar': False})
        with k2:
            st.markdown(f'<div class="metric-card"><div class="metric-label">Total Gross Profit</div><div class="metric-value">{fmt_val(total_profit)}</div>{fmt_delta(delta_pct(total_profit,prev_profit))}</div>', unsafe_allow_html=True)
            st.plotly_chart(sparkline_fig(gp_mon, gp_pmon, 'Gross Profit'), use_container_width=True, config={'displayModeBar': False})
        with k3:
            st.markdown(f'<div class="metric-card"><div class="metric-label">Total Quantity</div><div class="metric-value">{int(total_qty):,}</div>{fmt_delta(delta_pct(total_qty,prev_qty))}</div>', unsafe_allow_html=True)
            st.plotly_chart(sparkline_fig(q_mon, q_pmon, 'Quantity'), use_container_width=True, config={'displayModeBar': False})
        with k4:
            margin_cls = 'margin-good' if margin_pct >= 30 else ('margin-warn' if margin_pct >= 15 else 'margin-bad')
            margin_tip = 'Sehat ✓' if margin_pct >= 30 else ('Cukup ⚠' if margin_pct >= 15 else 'Perhatian ✗')
            m_mon = gp_mon / s_mon.replace(0, float('nan')) * 100
            m_pmon = gp_pmon / s_pmon.replace(0, float('nan')) * 100
            m_mon = m_mon.fillna(0); m_pmon = m_pmon.fillna(0)
            st.markdown(
                f'<div class="metric-card">'
                f'<div class="metric-label">Profit Margin</div>'
                f'<div class="metric-value">{margin_pct:.1f}%'
                f' <span class="margin-badge {margin_cls}">{margin_tip}</span></div>'
                f'{fmt_delta(delta_pct(margin_pct, prev_margin))}'
                f'</div>',
                unsafe_allow_html=True
            )
            st.plotly_chart(sparkline_fig(m_mon, m_pmon, 'Margin %'), use_container_width=True, config={'displayModeBar': False})

        # Best / Worst Week Insight
        df_wi = df.copy()
        df_wi['__week__'] = df_wi['__date__'].dt.isocalendar().week.astype(int)
        weekly_kpi = df_wi.groupby('__week__').agg(Sales=('__sales__','sum'), Profit=('__profit__','sum')).reset_index()
        if len(weekly_kpi) > 0:
            best_w  = weekly_kpi.loc[weekly_kpi['Sales'].idxmax()]
            worst_w = weekly_kpi.loc[weekly_kpi['Sales'].idxmin()]
            ic1, ic2, ic3 = st.columns(3)
            with ic1:
                st.markdown(
                    f'<div class="insight-card insight-best">'
                    f'<div class="insight-icon">🏆</div>'
                    f'<div><div class="insight-label">Best Week</div>'
                    f'<div class="insight-val">Week {int(best_w["__week__"])} — {fmt_val(best_w["Sales"])}</div>'
                    f'<div style="font-size:11px;color:#555;">Profit: {fmt_val(best_w["Profit"])}</div></div>'
                    f'</div>', unsafe_allow_html=True
                )
            with ic2:
                st.markdown(
                    f'<div class="insight-card insight-worst">'
                    f'<div class="insight-icon">⚠️</div>'
                    f'<div><div class="insight-label">Worst Week</div>'
                    f'<div class="insight-val">Week {int(worst_w["__week__"])} — {fmt_val(worst_w["Sales"])}</div>'
                    f'<div style="font-size:11px;color:#555;">Profit: {fmt_val(worst_w["Profit"])}</div></div>'
                    f'</div>', unsafe_allow_html=True
                )
            with ic3:
                if len(weekly_kpi) >= 2:
                    last4 = weekly_kpi.tail(4)
                    trend_slope = np.polyfit(range(len(last4)), last4['Sales'].values, 1)[0]
                    trend_icon  = '📈' if trend_slope >= 0 else '📉'
                    trend_label = 'Tren Naik' if trend_slope >= 0 else 'Tren Turun'
                    trend_cls   = 'insight-best' if trend_slope >= 0 else 'insight-worst'
                    st.markdown(
                        f'<div class="insight-card {trend_cls}">'
                        f'<div class="insight-icon">{trend_icon}</div>'
                        f'<div><div class="insight-label">4-Week Trend</div>'
                        f'<div class="insight-val">{trend_label}</div>'
                        f'<div style="font-size:11px;color:#555;">Slope: {fmt_val(abs(trend_slope))}/minggu</div></div>'
                        f'</div>', unsafe_allow_html=True
                    )
        st.markdown('<div style="margin-top:8px;"></div>', unsafe_allow_html=True)

    # ── Header ────────────────────────────────────────────────────────────────
    hcol1, hcol2 = st.columns([7, 3])
    with hcol1:
        if dashboard_choice == "🚚 Shipping & Fulfillment Dashboard":
            dash_title = "🚚 Shipping &amp; Fulfillment Dashboard"
            subtitle_html = ""
        elif dashboard_choice == "💸 Discount & Pricing Dashboard":
            dash_title = "💸 Discount &amp; Pricing Dashboard"
            subtitle_html = ""
        else:
            dash_title = "📊 Sales Dashboard"
            subtitle_html = (
                f'<div style="font-size:12px; color:#888; margin-bottom:12px;">'
                f'{sel_year} vs. {prev_year} &nbsp;'
                f'<span style="color:#27ae60;">&#9679; Highest Month</span> &nbsp;'
                f'<span style="color:#e74c3c;">&#9679; Lowest Month</span>'
                f'</div>'
            )
        st.markdown(
            f'<div style="display:flex; align-items:center; gap:12px; margin-bottom:8px;">'
            f'<span style="font-size:28px; font-weight:900; color:#111;">{dash_title}</span>'
            f'<span style="font-size:28px; font-weight:900; color:#27ae60;">| {sel_year}</span>'
            f'</div>'
            f'{subtitle_html}',
            unsafe_allow_html=True
        )
    with hcol2:
        render_export_button()

    # ── KPI Cards (hanya di non-Shipping) ─────────────────────────────────────
    if dashboard_choice != "🚚 Shipping & Fulfillment Dashboard" and dashboard_choice != "💸 Discount & Pricing Dashboard":
        render_sales_kpi()

    # ── Dashboard Render ─────────────────────────────────────────────────────
    if dashboard_choice == "📂 Category Contribution Dashboard":
        # ═══════════════════════════════════════════════════════════════════
        # DASHBOARD 2 — Category Contribution
        # ═══════════════════════════════════════════════════════════════════
        left, right = st.columns([6, 4])

        with left:
            st.markdown(
                f'<div class="section-title" style="margin-bottom:2px;">Sales &amp; Profit Trends Over Time</div>'
                f'<div style="font-size:11px; color:#888; margin-bottom:6px;">'
                f'  <span style="color:#111;font-weight:700;">{sel_year}</span> &nbsp;'
                f'  <span style="color:#27ae60;">● Above</span> &nbsp;'
                f'  <span style="color:#e74c3c;">● Below</span>'
                f'</div>',
                unsafe_allow_html=True
            )


            # Build weekly data for Overview
            df_week_ov = df.copy()
            df_week_ov['__week__'] = df_week_ov['__date__'].dt.isocalendar().week.astype(int)
            weekly_ov = df_week_ov.groupby('__week__').agg(
                Sales=('__sales__', 'sum'), Profit=('__profit__', 'sum')
            ).reset_index()

            avg_sales_ov  = weekly_ov['Sales'].mean()
            avg_profit_ov = weekly_ov['Profit'].mean()

            fig_combined = make_subplots(
                rows=2, cols=1,
                shared_xaxes=True,
                vertical_spacing=0.06,
                row_heights=[0.55, 0.45]
            )

            # ── Sales bars ──
            s_colors = ['#27ae60' if v >= avg_sales_ov else '#e74c3c' for v in weekly_ov['Sales']]
            s_max = max(weekly_ov['Sales'].max(), avg_sales_ov) if weekly_ov['Sales'].max() > 0 else 1
            s_ticks = list(np.linspace(0, s_max * 1.1, 5))
            s_tips = [
                f"<b>Week {int(w)}</b><br>Sales: {fmt_axis(v)}<br>Avg.Sales: {fmt_axis(avg_sales_ov)}<br>{'▲ Above' if v >= avg_sales_ov else '▼ Below'} Average"
                for w, v in zip(weekly_ov['__week__'], weekly_ov['Sales'])
            ]
            fig_combined.add_trace(go.Bar(
                x=weekly_ov['__week__'], y=weekly_ov['Sales'],
                marker_color=s_colors, showlegend=False, width=0.7,
                hovertemplate='%{customdata}<extra></extra>',
                customdata=s_tips,
                hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
            ), row=1, col=1)
            # Avg.Sales line
            fig_combined.add_trace(go.Scatter(
                x=weekly_ov['__week__'], y=[avg_sales_ov]*len(weekly_ov),
                mode='lines',
                line=dict(color='#555', dash='dash', width=1.5),
                showlegend=False, hoverinfo='skip'
            ), row=1, col=1)
            # Sales trend line
            if len(weekly_ov) >= 2:
                z_s = np.polyfit(weekly_ov['__week__'], weekly_ov['Sales'], 1)
                trend_s = np.poly1d(z_s)(weekly_ov['__week__'])
                trend_color_s = '#27ae60' if z_s[0] >= 0 else '#e74c3c'
                fig_combined.add_trace(go.Scatter(
                    x=weekly_ov['__week__'], y=trend_s,
                    mode='lines', line=dict(color=trend_color_s, width=2, dash='dot'),
                    showlegend=False, hoverinfo='skip', opacity=0.7
                ), row=1, col=1)

            # ── Profit bars ──
            p_colors = ['#27ae60' if v >= avg_profit_ov else '#e74c3c' for v in weekly_ov['Profit']]
            p_max = max(weekly_ov['Profit'].max(), avg_profit_ov) if weekly_ov['Profit'].max() > 0 else 1
            p_ticks = list(np.linspace(0, p_max * 1.1, 5))
            p_tips = [
                f"<b>Week {int(w)}</b><br>Profit: {fmt_axis(v)}<br>Avg.Profit: {fmt_axis(avg_profit_ov)}<br>{'▲ Above' if v >= avg_profit_ov else '▼ Below'} Average"
                for w, v in zip(weekly_ov['__week__'], weekly_ov['Profit'])
            ]
            fig_combined.add_trace(go.Bar(
                x=weekly_ov['__week__'], y=weekly_ov['Profit'],
                marker_color=p_colors, showlegend=False, width=0.7,
                hovertemplate='%{customdata}<extra></extra>',
                customdata=p_tips,
                hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
            ), row=2, col=1)
            # Avg.Profit line
            fig_combined.add_trace(go.Scatter(
                x=weekly_ov['__week__'], y=[avg_profit_ov]*len(weekly_ov),
                mode='lines',
                line=dict(color='#555', dash='dash', width=1.5),
                showlegend=False, hoverinfo='skip'
            ), row=2, col=1)
            # Profit trend line
            if len(weekly_ov) >= 2:
                z_p = np.polyfit(weekly_ov['__week__'], weekly_ov['Profit'], 1)
                trend_p = np.poly1d(z_p)(weekly_ov['__week__'])
                trend_color_p = '#27ae60' if z_p[0] >= 0 else '#e74c3c'
                fig_combined.add_trace(go.Scatter(
                    x=weekly_ov['__week__'], y=trend_p,
                    mode='lines', line=dict(color=trend_color_p, width=2, dash='dot'),
                    showlegend=False, hoverinfo='skip', opacity=0.7
                ), row=2, col=1)

            # Mid-point week for label anchor
            mid_week = int(weekly_ov['__week__'].median()) if len(weekly_ov) else 26
            fig_combined.update_layout(
                height=420,
                plot_bgcolor='white', paper_bgcolor='white',
                margin=dict(l=70, r=10, t=10, b=30),
                showlegend=False,
                annotations=[
                    dict(
                        x=mid_week, y=avg_sales_ov,
                        xref='x', yref='y',
                        text=f'<b>Avg.Sales: {fmt_axis(avg_sales_ov)}</b>',
                        showarrow=False,
                        font=dict(size=10, color='#333'),
                        bgcolor='rgba(255,255,255,0.75)',
                        bordercolor='#bbb', borderwidth=1,
                        xanchor='center', yanchor='bottom'
                    ),
                    dict(
                        x=mid_week, y=avg_profit_ov,
                        xref='x2', yref='y2',
                        text=f'<b>Avg.Profit: {fmt_axis(avg_profit_ov)}</b>',
                        showarrow=False,
                        font=dict(size=10, color='#333'),
                        bgcolor='rgba(255,255,255,0.75)',
                        bordercolor='#bbb', borderwidth=1,
                        xanchor='center', yanchor='bottom'
                    ),
                ]
            )
            fig_combined.update_xaxes(tickfont_size=9, dtick=10, showgrid=False, row=2, col=1)
            fig_combined.update_xaxes(showticklabels=False, showgrid=False, row=1, col=1)
            fig_combined.update_yaxes(
                tickvals=s_ticks, ticktext=[fmt_axis(v) for v in s_ticks],
                title='<b>Sales</b>', title_font=dict(size=11, color='#111'), tickfont_size=9,
                row=1, col=1
            )
            fig_combined.update_yaxes(
                tickvals=p_ticks, ticktext=[fmt_axis(v) for v in p_ticks],
                title='<b>Profit</b>', title_font=dict(size=11, color='#111'), tickfont_size=9,
                row=2, col=1
            )
            st.plotly_chart(fig_combined, use_container_width=True, config={'displayModeBar': False})

            # ── Top 5 Cities by Sales ─────────────────────────────────────
            st.markdown('<div class="section-title" style="margin-top:10px;">Top 5 Cities by Sales</div>', unsafe_allow_html=True)
            city_curr = df.groupby('__city__').agg(Sales=('__sales__','sum'), Profit=('__profit__','sum')).reset_index()
            city_curr = city_curr[city_curr['__city__'] != 'N/A'].sort_values('Sales', ascending=False).head(5)
            if len(city_curr) > 0:
                city_curr['Margin'] = (city_curr['Profit'] / city_curr['Sales'] * 100).round(1)
                city_max = city_curr['Sales'].max()
                city_html = '<div style="display:flex;flex-direction:column;gap:5px;">'
                city_colors = ['#1a1a2e','#2980b9','#27ae60','#e67e22','#e74c3c']
                for i, (_, row) in enumerate(city_curr.iterrows()):
                    bar_w = int(row['Sales'] / city_max * 100)
                    mgn_cls = 'margin-good' if row['Margin'] >= 30 else ('margin-warn' if row['Margin'] >= 15 else 'margin-bad')
                    city_html += (
                        f'<div style="background:white;border-radius:6px;padding:7px 10px;">'
                        f'<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:3px;">'
                        f'<span style="font-size:12px;font-weight:700;color:#222;">{row["__city__"]}</span>'
                        f'<span style="font-size:11px;color:#555;">{fmt_val(row["Sales"])} '
                        f'<span class="margin-badge {mgn_cls}">{row["Margin"]:.1f}%</span></span>'
                        f'</div>'
                        f'<div style="background:#f0f2f6;border-radius:4px;height:6px;">'
                        f'<div style="background:{city_colors[i]};width:{bar_w}%;height:6px;border-radius:4px;"></div>'
                        f'</div></div>'
                    )
                city_html += '</div>'
                st.markdown(city_html, unsafe_allow_html=True)

        with right:
            st.markdown(
                f'<div class="section-title" style="margin-bottom:2px;">Top 5 Category Contribution</div>'
                f'<div style="font-size:11px; color:#888; margin-bottom:6px;">'
                f'  <span style="color:#111;font-weight:700;">{sel_year}</span> Sales by Category'
                f'</div>',
                unsafe_allow_html=True
            )
            cat_curr = df.groupby('__category__')['__sales__'].sum().reset_index()
            cat_curr.columns = ['Category', 'Sales']
            cat_curr = cat_curr.sort_values('Sales', ascending=False).head(5)
            total_top5 = cat_curr['Sales'].sum()

            donut_colors = ['#1a1a2e','#2980b9','#27ae60','#e67e22','#e74c3c']
            donut_tips = [
                f"<b>{row['Category']}</b><br>Sales: {fmt_val(row['Sales'])}<br>Share: {row['Sales']/total_top5*100:.1f}%"
                for _, row in cat_curr.iterrows()
            ]

            # Build per-slice text: hide label+percent for slices < 5% to avoid overflow
            donut_text = []
            for _, row in cat_curr.iterrows():
                pct = row['Sales'] / total_top5 * 100 if total_top5 else 0
                if pct >= 5:
                    short = row['Category'][:10] + '…' if len(row['Category']) > 10 else row['Category']
                    donut_text.append(f"{short}<br>{pct:.1f}%")
                else:
                    donut_text.append("")  # hide label for tiny slices

            fig_donut = go.Figure(go.Pie(
                labels=cat_curr['Category'],
                values=cat_curr['Sales'],
                hole=0.55,
                marker=dict(colors=donut_colors, line=dict(color='white', width=2)),
                text=donut_text,
                textinfo='text',
                textposition='inside',
                insidetextorientation='horizontal',
                textfont=dict(size=11, family='Arial, sans-serif', color='white'),
                hovertemplate='%{customdata}<extra></extra>',
                customdata=donut_tips,
                hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=12, color='#111')),
                sort=True,
                direction='clockwise'
            ))
            fig_donut.update_layout(
                height=300,
                margin=dict(l=30, r=30, t=20, b=10),
                paper_bgcolor='white',
                showlegend=False,
                annotations=[dict(
                    text=f'<b>Top 5</b><br>Categories',
                    x=0.5, y=0.5, font_size=13, showarrow=False,
                    font=dict(color='#333', family='Arial, sans-serif')
                )]
            )
            st.plotly_chart(fig_donut, use_container_width=True, config={'displayModeBar': False})

            # Legend below donut
            legend_html = '<div style="display:flex;flex-wrap:wrap;gap:6px 12px;margin-top:-8px;margin-bottom:8px;">'
            for i, (_, row) in enumerate(cat_curr.iterrows()):
                pct = row['Sales'] / total_top5 * 100 if total_top5 else 0
                legend_html += (
                    f'<div style="display:flex;align-items:center;gap:4px;font-size:11px;color:#333;">'
                    f'<span style="width:10px;height:10px;border-radius:50%;background:{donut_colors[i]};display:inline-block;"></span>'
                    f'<span><b>{row["Category"]}</b> — {fmt_val(row["Sales"])} ({pct:.1f}%)</span>'
                    f'</div>'
                )
            legend_html += '</div>'
            st.markdown(legend_html, unsafe_allow_html=True)

            # ── Top 5 Product in Sales ────────────────────────────────────
            st.markdown('<div class="section-title" style="margin-top:10px;">Top 5 Product in Sales</div>', unsafe_allow_html=True)
            top10 = df.groupby(['__product__', '__category__']).agg(
                __sales__=('__sales__','sum'), __profit__=('__profit__','sum'), __qty__=('__qty__','sum')
            ).reset_index().nlargest(5, '__sales__')
            top10_prev = df_prev.groupby('__product__')['__sales__'].sum()
            rows_html = ""
            for _, row in top10.iterrows():
                pname = row['__product__'][:24] + '…' if len(row['__product__']) > 24 else row['__product__']
                cv = row['__sales__']; pv = top10_prev.get(row['__product__'], 0)
                diff = ((cv - pv) / pv * 100) if pv else 0
                margin = (row['__profit__'] / cv * 100) if cv else 0
                col_d = '#27ae60' if diff >= 0 else '#e74c3c'
                mgn_cls = 'margin-good' if margin >= 30 else ('margin-warn' if margin >= 15 else 'margin-bad')
                rows_html += (
                    f"<tr><td>{pname}</td><td>{row['__category__']}</td><td>{fmt_val(cv)}</td>"
                    f"<td style='text-align:center;'>{int(row['__qty__']):,}</td>"
                    f"<td style='color:{col_d};font-weight:700;'>{('+' if diff>=0 else '')}{diff:.1f}%</td>"
                    f"<td><span class='margin-badge {mgn_cls}'>{margin:.1f}%</span></td></tr>"
                )
            st.markdown(f"""<table class="top5-table"><thead><tr>
                <th>Product</th><th>Category</th><th>Sales</th><th style='text-align:center;'>Qty</th><th>vs PY</th><th>Margin</th>
                </tr></thead><tbody>{rows_html}</tbody></table>""", unsafe_allow_html=True)

    elif dashboard_choice == "📊 Overview Dashboard":
        # ═══════════════════════════════════════════════════════════════════
        # DASHBOARD 1 — Overview (weekly trends + donut)
        # ═══════════════════════════════════════════════════════════════════
        col_left, col_right = st.columns([5, 5])

        # ── LEFT: Sales & Profit By Category ──────────────────────────────
        with col_left:
            st.markdown(
                f'<div class="section-title" style="margin-bottom:2px;">Sales &amp; Profit By Category</div>'
                f'<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:4px;">'
                f'<span style="font-size:12px;color:#111;font-weight:700;">{sel_year} Sales vs. <span style="color:#888;font-weight:400;">{prev_year} Sales</span></span>'
                f'<span style="font-size:11px;color:#888;">{sel_year} &nbsp;<span style="color:#2980b9;">● Profit</span> &nbsp;<span style="color:#e67e22;">● Loss</span></span>'
                f'</div>',
                unsafe_allow_html=True
            )

            cat_sales_cy  = df.groupby('__category__')['__sales__'].sum()
            cat_sales_py  = df_prev.groupby('__category__')['__sales__'].sum()
            cat_profit_cy = df.groupby('__category__')['__profit__'].sum()
            all_cats_v2   = sorted(set(cat_sales_cy.index) | set(cat_sales_py.index), reverse=True)

            row_height   = 28
            chart_height = max(420, len(all_cats_v2) * row_height + 80)

            # Tooltips for sales bars
            cy_tips = []
            for cat in all_cats_v2:
                cy_v     = cat_sales_cy.get(cat, 0)
                py_v     = cat_sales_py.get(cat, 0)
                diff_pct = ((cy_v - py_v) / py_v * 100) if py_v else 0
                arrow    = '▲' if diff_pct >= 0 else '▼'
                profit_v = cat_profit_cy.get(cat, 0)
                margin_v = (profit_v / cy_v * 100) if cy_v else 0
                cy_tips.append(
                    f"<b>Category: {cat}</b><br>"
                    f"Sales of {sel_year}: {fmt_val(cy_v)}<br>"
                    f"Sales of {prev_year}: {fmt_val(py_v)}<br>"
                    f"% Diff Sales: {arrow} {abs(diff_pct):.1f}%<br>"
                    f"Profit of {sel_year}: {fmt_val(profit_v)}<br>"
                    f"Margin: {margin_v:.1f}%"
                )

            # Sales diff CY vs PY — positive = grew (blue right), negative = declined (orange left)
            diff_vals   = [cat_sales_cy.get(c, 0) - cat_sales_py.get(c, 0) for c in all_cats_v2]
            profit_colors = ['#2980b9' if v >= 0 else '#e67e22' for v in diff_vals]
            profit_vals = diff_vals
            profit_tips   = []
            for c in all_cats_v2:
                cy_v  = cat_sales_cy.get(c, 0)
                py_v  = cat_sales_py.get(c, 0)
                diff  = cy_v - py_v
                label = 'Profit' if diff >= 0 else 'Loss'
                profit_tips.append(
                    f"<b>{c}</b><br>{label}: {fmt_val(abs(diff))}<br>"
                    f"Sales {sel_year}: {fmt_val(cy_v)}<br>"
                    f"Sales {prev_year}: {fmt_val(py_v)}"
                )

            fig_cat2 = make_subplots(
                rows=1, cols=2,
                column_widths=[0.58, 0.42],
                shared_yaxes=True,
                horizontal_spacing=0.02
            )

            # ── Col 1: PY bar (grey, wider) behind CY bar (dark, narrower)
            fig_cat2.add_trace(go.Bar(
                y=all_cats_v2,
                x=[cat_sales_py.get(c, 0) for c in all_cats_v2],
                orientation='h',
                marker=dict(color='#b0b0b0', line=dict(width=0)),
                name=f'{prev_year} Sales',
                showlegend=True,
                hoverinfo='skip',
                width=0.5
            ), row=1, col=1)

            fig_cat2.add_trace(go.Bar(
                y=all_cats_v2,
                x=[cat_sales_cy.get(c, 0) for c in all_cats_v2],
                orientation='h',
                marker=dict(color='#1a1a2e', line=dict(width=0)),
                name=f'{sel_year} Sales',
                showlegend=True,
                width=0.3,
                hovertemplate='%{customdata}<extra></extra>',
                customdata=cy_tips,
                hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=12, color='#111'))
            ), row=1, col=1)

            # ── Col 2: Profit (right, blue) / Loss (left, orange) diverging
            fig_cat2.add_trace(go.Bar(
                y=all_cats_v2,
                x=profit_vals,
                orientation='h',
                marker=dict(color=profit_colors, line=dict(width=0)),
                name='Profit/Loss',
                showlegend=True,
                width=0.5,
                hovertemplate='%{customdata}<extra></extra>',
                customdata=profit_tips,
                hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=12, color='#111'))
            ), row=1, col=2)

            # Zero line for profit chart
            fig_cat2.add_vline(x=0, line_width=1, line_color='#999', row=1, col=2)

            fig_cat2.update_layout(
                height=chart_height,
                barmode='overlay',
                plot_bgcolor='white', paper_bgcolor='white',
                margin=dict(l=10, r=10, t=10, b=10),
                showlegend=False,
                bargap=0.3,
            )
            fig_cat2.update_xaxes(visible=False, row=1, col=1)
            fig_cat2.update_xaxes(visible=False, row=1, col=2)
            fig_cat2.update_yaxes(tickfont=dict(size=10, color='#111', family='Arial, sans-serif'), autorange='reversed', row=1, col=1)
            fig_cat2.update_yaxes(showticklabels=False, autorange='reversed', row=1, col=2)

            st.plotly_chart(fig_cat2, use_container_width=True, config={'displayModeBar': False})

        # ── RIGHT: Sales & Profit Trends per Week ──────────────────────────
        with col_right:
            st.markdown(
                f'<div class="section-title" style="margin-bottom:2px;">Sales &amp; Profit Trends over Time</div>'
                f'<div style="font-size:11px;color:#888;margin-bottom:4px;">{sel_year} &nbsp;<span style="color:#27ae60;">● Above</span> &nbsp;<span style="color:#e74c3c;">● Below</span></div>',
                unsafe_allow_html=True
            )


            # Build weekly data
            df_week = df.copy()
            df_week['__week__'] = df_week['__date__'].dt.isocalendar().week.astype(int)
            weekly = df_week.groupby('__week__').agg(
                Sales=('__sales__', 'sum'), Profit=('__profit__', 'sum')
            ).reset_index()

            avg_sales_w  = weekly['Sales'].mean()
            avg_profit_w = weekly['Profit'].mean()

            def weekly_bar_combined(weekly_df, avg_s, avg_p):
                from plotly.subplots import make_subplots
                import numpy as np
                fig_w = make_subplots(
                    rows=2, cols=1,
                    shared_xaxes=True,
                    vertical_spacing=0.06,
                    row_heights=[0.55, 0.45]
                )
                # Sales
                s_colors = ['#27ae60' if v >= avg_s else '#e74c3c' for v in weekly_df['Sales']]
                sales_list = weekly_df['Sales'].tolist()
                weeks_list = weekly_df['__week__'].tolist()
                s_tips = []
                for idx, (w, v) in enumerate(zip(weeks_list, sales_list)):
                    prev_v = sales_list[idx-1] if idx > 0 else None
                    wow = f"<br>vs prev week: {'▲' if prev_v is not None and v >= prev_v else '▼'} {fmt_val(abs(v - prev_v)) if prev_v is not None else 'N/A'}" if prev_v is not None else ""
                    s_tips.append(f"<b>Week {int(w)}</b><br>Sales: {fmt_val(v)}<br>Avg.Sales: {fmt_val(avg_s)}<br>{'▲ Above' if v >= avg_s else '▼ Below'} Average{wow}")
                s_max = max(weekly_df['Sales'].max(), avg_s) if weekly_df['Sales'].max() > 0 else 1
                s_ticks = list(np.linspace(0, s_max * 1.1, 5))
                fig_w.add_trace(go.Bar(
                    x=weekly_df['__week__'], y=weekly_df['Sales'],
                    marker_color=s_colors, showlegend=False, width=0.7,
                    hovertemplate='%{customdata}<extra></extra>',
                    customdata=s_tips,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ), row=1, col=1)
                fig_w.add_trace(go.Scatter(
                    x=weekly_df['__week__'], y=[avg_s]*len(weekly_df),
                    mode='lines',
                    line=dict(color='#555', dash='dash', width=1.5),
                    showlegend=False, hoverinfo='skip'
                ), row=1, col=1)
                # Sales trend line
                if len(weekly_df) >= 2:
                    z_s = np.polyfit(weekly_df['__week__'], weekly_df['Sales'], 1)
                    ts  = np.poly1d(z_s)(weekly_df['__week__'])
                    fig_w.add_trace(go.Scatter(
                        x=weekly_df['__week__'], y=ts, mode='lines',
                        line=dict(color='#27ae60' if z_s[0] >= 0 else '#e74c3c', width=2, dash='dot'),
                        showlegend=False, hoverinfo='skip', opacity=0.7
                    ), row=1, col=1)
                # Profit
                p_colors = ['#27ae60' if v >= avg_p else '#e74c3c' for v in weekly_df['Profit']]
                profit_list = weekly_df['Profit'].tolist()
                p_tips = []
                for idx, (w, v) in enumerate(zip(weeks_list, profit_list)):
                    prev_v = profit_list[idx-1] if idx > 0 else None
                    wow = f"<br>vs prev week: {'▲' if prev_v is not None and v >= prev_v else '▼'} {fmt_val(abs(v - prev_v)) if prev_v is not None else 'N/A'}" if prev_v is not None else ""
                    p_tips.append(f"<b>Week {int(w)}</b><br>Profit: {fmt_val(v)}<br>Avg.Profit: {fmt_val(avg_p)}<br>{'▲ Above' if v >= avg_p else '▼ Below'} Average{wow}")
                p_max = max(weekly_df['Profit'].max(), avg_p) if weekly_df['Profit'].max() > 0 else 1
                p_ticks = list(np.linspace(0, p_max * 1.1, 5))
                fig_w.add_trace(go.Bar(
                    x=weekly_df['__week__'], y=weekly_df['Profit'],
                    marker_color=p_colors, showlegend=False, width=0.7,
                    hovertemplate='%{customdata}<extra></extra>',
                    customdata=p_tips,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ), row=2, col=1)
                fig_w.add_trace(go.Scatter(
                    x=weekly_df['__week__'], y=[avg_p]*len(weekly_df),
                    mode='lines',
                    line=dict(color='#555', dash='dash', width=1.5),
                    showlegend=False, hoverinfo='skip'
                ), row=2, col=1)
                # Profit trend line
                if len(weekly_df) >= 2:
                    z_p = np.polyfit(weekly_df['__week__'], weekly_df['Profit'], 1)
                    tp  = np.poly1d(z_p)(weekly_df['__week__'])
                    fig_w.add_trace(go.Scatter(
                        x=weekly_df['__week__'], y=tp, mode='lines',
                        line=dict(color='#27ae60' if z_p[0] >= 0 else '#e74c3c', width=2, dash='dot'),
                        showlegend=False, hoverinfo='skip', opacity=0.7
                    ), row=2, col=1)

                mid_w = int(weekly_df['__week__'].median()) if len(weekly_df) else 26
                fig_w.update_layout(
                    height=chart_height,
                    plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=65, r=10, t=5, b=30),
                    showlegend=False,
                    annotations=[
                        dict(
                            x=mid_w, y=avg_s,
                            xref='x', yref='y',
                            text=f'<b>Avg.Sales: {fmt_val(avg_s)}</b>',
                            showarrow=False,
                            font=dict(size=10, color='#333'),
                            bgcolor='rgba(255,255,255,0.75)',
                            bordercolor='#bbb', borderwidth=1,
                            xanchor='center', yanchor='bottom'
                        ),
                        dict(
                            x=mid_w, y=avg_p,
                            xref='x2', yref='y2',
                            text=f'<b>Avg.Profit: {fmt_val(avg_p)}</b>',
                            showarrow=False,
                            font=dict(size=10, color='#333'),
                            bgcolor='rgba(255,255,255,0.75)',
                            bordercolor='#bbb', borderwidth=1,
                            xanchor='center', yanchor='bottom'
                        ),
                    ]
                )
                fig_w.update_xaxes(tickfont_size=9, dtick=10, showgrid=False, row=2, col=1)
                fig_w.update_xaxes(showticklabels=False, showgrid=False, row=1, col=1)
                fig_w.update_yaxes(
                    tickvals=s_ticks, ticktext=[fmt_val(v) for v in s_ticks],
                    title='<b>Sales</b>', title_font=dict(size=11, color='#111'), tickfont_size=9, row=1, col=1
                )
                fig_w.update_yaxes(
                    tickvals=p_ticks, ticktext=[fmt_val(v) for v in p_ticks],
                    title='<b>Profit</b>', title_font=dict(size=11, color='#111'), tickfont_size=9, row=2, col=1
                )
                return fig_w

            st.plotly_chart(weekly_bar_combined(weekly, avg_sales_w, avg_profit_w), use_container_width=True, config={'displayModeBar': False})

        # ── Overview ROW 2: Customer Type Breakdown ───────────────────────────
        if col_map.get('customer', '(tidak dipakai)') != '(tidak dipakai)':
            st.markdown('<div style="margin-top:4px;"></div>', unsafe_allow_html=True)
            ov_c1, ov_c2, ov_c3 = st.columns([4, 3, 3])

            cust_cy = df[df['__customer__'] != 'N/A'].groupby('__customer__').agg(
                Sales=('__sales__', 'sum'), Profit=('__profit__', 'sum'), Orders=('__sales__', 'count')
            ).reset_index()
            cust_py = df_prev[df_prev['__customer__'] != 'N/A'].groupby('__customer__')['__sales__'].sum()
            cust_cy['SalesPY']  = cust_cy['__customer__'].map(cust_py).fillna(0)
            cust_cy['GrowthPct']= ((cust_cy['Sales'] - cust_cy['SalesPY']) / cust_cy['SalesPY'].replace(0, float('nan')) * 100).fillna(0).round(1)
            cust_cy['Margin']   = (cust_cy['Profit'] / cust_cy['Sales'] * 100).round(1)
            cust_cy = cust_cy.sort_values('Sales', ascending=False)
            total_cust_sales = cust_cy['Sales'].sum()

            with ov_c1:
                st.markdown('<div class="section-title">Sales by Customer Type</div>', unsafe_allow_html=True)
                cust_colors_map = ['#1a1a2e','#2980b9','#27ae60','#e67e22','#e74c3c']
                cust_html = '<div style="display:flex;flex-direction:column;gap:5px;">'
                for i, (_, row) in enumerate(cust_cy.iterrows()):
                    share  = row['Sales'] / total_cust_sales * 100 if total_cust_sales else 0
                    bar_w  = int(share)
                    color  = cust_colors_map[i % len(cust_colors_map)]
                    g_cls  = '#27ae60' if row['GrowthPct'] >= 0 else '#e74c3c'
                    g_arr  = '▲' if row['GrowthPct'] >= 0 else '▼'
                    mgn_cls= 'margin-good' if row['Margin'] >= 30 else ('margin-warn' if row['Margin'] >= 15 else 'margin-bad')
                    cust_html += (
                        f'<div style="background:white;border-radius:6px;padding:7px 10px;">'
                        f'<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:3px;">'
                        f'<span style="font-size:12px;font-weight:700;color:#222;">{row["__customer__"]}</span>'
                        f'<span style="font-size:11px;">{fmt_val(row["Sales"])} &nbsp;'
                        f'<span class="margin-badge {mgn_cls}">{row["Margin"]:.1f}%</span></span>'
                        f'</div>'
                        f'<div style="background:#f0f2f6;border-radius:4px;height:5px;margin-bottom:3px;">'
                        f'<div style="background:{color};width:{bar_w}%;height:5px;border-radius:4px;"></div>'
                        f'</div>'
                        f'<div style="display:flex;justify-content:space-between;">'
                        f'<span style="font-size:10px;color:#888;">{share:.1f}% of total</span>'
                        f'<span style="font-size:10px;color:{g_cls};font-weight:700;">{g_arr} {abs(row["GrowthPct"]):.1f}% vs PY</span>'
                        f'</div></div>'
                    )
                cust_html += '</div>'
                st.markdown(cust_html, unsafe_allow_html=True)

            with ov_c2:
                st.markdown('<div class="section-title">Segment Share (Sales)</div>', unsafe_allow_html=True)
                cust_tips_pie = [
                    f"<b>{r['__customer__']}</b><br>Sales: {fmt_val(r['Sales'])}<br>Share: {r['Sales']/total_cust_sales*100:.1f}%<br>Orders: {int(r['Orders']):,}"
                    for _, r in cust_cy.iterrows()
                ]
                fig_cpie = go.Figure(go.Pie(
                    labels=cust_cy['__customer__'],
                    values=cust_cy['Sales'],
                    hole=0.52,
                    marker=dict(colors=cust_colors_map[:len(cust_cy)], line=dict(color='white', width=2)),
                    textinfo='percent',
                    textfont=dict(size=10, color='white'),
                    hovertemplate='%{customdata}<extra></extra>',
                    customdata=cust_tips_pie,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    sort=True, direction='clockwise'
                ))
                fig_cpie.update_layout(
                    height=220, margin=dict(l=5, r=5, t=5, b=5),
                    paper_bgcolor='white', showlegend=False,
                    annotations=[dict(text='<b>Segment</b><br>Share', x=0.5, y=0.5,
                                      font=dict(size=11, color='#333'), showarrow=False)]
                )
                st.plotly_chart(fig_cpie, use_container_width=True, config={'displayModeBar': False})

            with ov_c3:
                st.markdown('<div class="section-title">Growth vs PY per Segment</div>', unsafe_allow_html=True)
                g_colors = ['#27ae60' if v >= 0 else '#e74c3c' for v in cust_cy['GrowthPct']]
                g_tips   = [
                    f"<b>{r['__customer__']}</b><br>Growth: {'▲' if r['GrowthPct']>=0 else '▼'} {abs(r['GrowthPct']):.1f}%<br>CY: {fmt_val(r['Sales'])}<br>PY: {fmt_val(r['SalesPY'])}"
                    for _, r in cust_cy.iterrows()
                ]
                max_abs_growth = cust_cy['GrowthPct'].abs().max() if len(cust_cy) else 10
                x_range = [-max_abs_growth * 1.6, max_abs_growth * 1.6]
                fig_cgrow = go.Figure(go.Bar(
                    y=cust_cy['__customer__'], x=cust_cy['GrowthPct'],
                    orientation='h', marker_color=g_colors, width=0.55,
                    hovertemplate='%{customdata}<extra></extra>', customdata=g_tips,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[f"{'+'if v>=0 else ''}{v:.1f}%" for v in cust_cy['GrowthPct']],
                    textposition='outside', textfont=dict(size=9, color='#111'),
                    cliponaxis=False
                ))
                fig_cgrow.add_vline(x=0, line_width=1.5, line_color='#999')
                n_segs = len(cust_cy)
                grow_h = max(220, n_segs * 42 + 40)
                fig_cgrow.update_layout(
                    height=grow_h, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=5, r=70, t=5, b=20),
                    xaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True,
                               gridcolor='#f0f0f0', range=x_range),
                    yaxis=dict(tickfont_size=10, tickfont_color='#111',
                               autorange='reversed', tickmode='array',
                               tickvals=list(cust_cy['__customer__']),
                               ticktext=list(cust_cy['__customer__'])),
                    showlegend=False
                )
                st.plotly_chart(fig_cgrow, use_container_width=True, config={'displayModeBar': False})

    elif dashboard_choice == "🚚 Shipping & Fulfillment Dashboard":
        has_ship = '__shiptime__' in df.columns and '__shipmode__' in df.columns

        if not has_ship or df['__shipmode__'].eq('N/A').all():
            st.warning("⚠️ Kolom Shipping belum dipetakan. Kembali ke Step 2 dan isi kolom Shipping.")
        else:
            # ── KPI shipping with YoY ─────────────────────────────────────────
            total_orders      = len(df)
            prev_total_orders = len(df_prev)
            avg_ship_time     = df['__shiptime__'].mean()
            prev_avg_ship     = df_prev['__shiptime__'].mean() if len(df_prev) else 0
            late_orders       = int((df['__shiptime__'] > 5).sum())
            prev_late_orders  = int((df_prev['__shiptime__'] > 5).sum()) if len(df_prev) else 0
            late_pct          = late_orders / total_orders * 100 if total_orders else 0
            prev_late_pct     = prev_late_orders / prev_total_orders * 100 if prev_total_orders else 0
            on_time_pct       = 100 - late_pct
            prev_on_time_pct  = 100 - prev_late_pct

            # on-time rate target slider
            ship_target = st.sidebar.slider("🎯 Target On-Time Rate (%)", min_value=50, max_value=100, value=80, step=5)

            sk1, sk2, sk3, sk4 = st.columns(4)
            with sk1:
                ord_delta = delta_pct(total_orders, prev_total_orders)
                st.markdown(
                    f'<div class="metric-card"><div class="metric-label">Total Orders</div>'
                    f'<div class="metric-value">{total_orders:,}</div>'
                    f'{fmt_delta(ord_delta)}</div>',
                    unsafe_allow_html=True
                )
            with sk2:
                # Lower is better for shipping time — invert delta color
                ship_diff = avg_ship_time - prev_avg_ship
                ship_cls  = 'metric-delta-pos' if ship_diff <= 0 else 'metric-delta-neg'
                ship_arrow = '▼' if ship_diff <= 0 else '▲'
                ship_sub  = f'<span class="{ship_cls}">{ship_arrow} {abs(ship_diff):.1f} hari vs. PY</span>' if prev_avg_ship else '<span style="color:#888;font-size:12px;">No PY data</span>'
                st.markdown(
                    f'<div class="metric-card"><div class="metric-label">Avg Shipping Time</div>'
                    f'<div class="metric-value">{avg_ship_time:.1f} hari</div>'
                    f'{ship_sub}</div>',
                    unsafe_allow_html=True
                )
            with sk3:
                # Late rate — lower is better, invert color
                late_diff = late_pct - prev_late_pct
                late_cls  = 'metric-delta-pos' if late_diff <= 0 else 'metric-delta-neg'
                late_arrow= '▼' if late_diff <= 0 else '▲'
                late_sub  = f'<span class="{late_cls}">{late_arrow} {abs(late_diff):.1f}pp vs. PY</span>' if prev_total_orders else ''
                st.markdown(
                    f'<div class="metric-card"><div class="metric-label">Late Orders (&gt;5 hari)</div>'
                    f'<div class="metric-value">{late_orders:,} <span style="font-size:14px;color:#888;">({late_pct:.1f}%)</span></div>'
                    f'{late_sub}</div>',
                    unsafe_allow_html=True
                )
            with sk4:
                ontime_ok    = on_time_pct >= ship_target
                ontime_icon  = '✓' if ontime_ok else '⚠️'
                ontime_label = f'Target {ship_target}% {"tercapai" if ontime_ok else "belum tercapai"}'
                ontime_color = '#27ae60' if ontime_ok else '#e74c3c'
                ontime_delta = delta_pct(on_time_pct, prev_on_time_pct)
                st.markdown(
                    f'<div class="metric-card"><div class="metric-label">On-Time Rate</div>'
                    f'<div class="metric-value" style="color:{ontime_color};">{on_time_pct:.1f}%</div>'
                    f'<div style="font-size:12px;color:{ontime_color};font-weight:600;">'
                    f'{ontime_icon} {ontime_label}</div>'
                    f'{fmt_delta(ontime_delta)}</div>',
                    unsafe_allow_html=True
                )

            st.markdown('<div style="margin-top:10px;"></div>', unsafe_allow_html=True)

            # ── Pre-compute all data needed for insights + charts ─────────────
            mode_df = df.groupby('__shipmode__').agg(
                Orders=('__sales__', 'count'),
                Sales=('__sales__', 'sum'),
                AvgTime=('__shiptime__', 'mean'),
                LateCount=('__shiptime__', lambda x: (x > 5).sum())
            ).reset_index().sort_values('Orders', ascending=False)
            mode_df['LateRate'] = (mode_df['LateCount'] / mode_df['Orders'] * 100).round(1)
            mode_df['AvgTime']  = mode_df['AvgTime'].round(1)
            total_ord = mode_df['Orders'].sum()
            mode_colors = {'Same Day': '#1a1a2e', 'Express Air': '#2980b9', 'Regular Air': '#27ae60', 'Delivery Truck': '#e67e22'}

            # Cross-tab data
            cross_df = df[(df['__priority__'] != 'N/A') & (df['__shipmode__'] != 'N/A')].copy()
            cross_df['IsLate'] = (cross_df['__shiptime__'] > 5).astype(int)
            cross_agg = cross_df.groupby(['__priority__', '__shipmode__']).agg(
                TotalOrders=('IsLate', 'count'),
                LateOrders=('IsLate', 'sum')
            ).reset_index()
            cross_agg['LateRate'] = (cross_agg['LateOrders'] / cross_agg['TotalOrders'] * 100).round(1)

            # City data
            city_all = df[df['__city__'] != 'N/A'].groupby('__city__').agg(
                TotalOrders=('__shiptime__', 'count'),
                LateOrders=('__shiptime__', lambda x: (x > 5).sum()),
                AvgTime=('__shiptime__', 'mean')
            ).reset_index()
            city_all['LateRate'] = (city_all['LateOrders'] / city_all['TotalOrders'] * 100).round(1)
            city_all['AvgTime']  = city_all['AvgTime'].round(1)

            # ── 3 Insight Cards (bawah KPI, sebelum charts) ──────────────────
            ic1, ic2, ic3 = st.columns(3)

            # Insight 1: Kombinasi Priority × Ship Mode Terburuk
            with ic1:
                if len(cross_agg) > 0:
                    worst_cross = cross_agg.loc[cross_agg['LateRate'].idxmax()]
                    st.markdown(
                        f'<div class="insight-card insight-worst">'
                        f'<div class="insight-icon">🚨</div>'
                        f'<div><div class="insight-label">Kombinasi Priority × Mode Terburuk</div>'
                        f'<div class="insight-val">{worst_cross["__priority__"]} × {worst_cross["__shipmode__"]}</div>'
                        f'<div style="font-size:11px;color:#555;">Late rate {worst_cross["LateRate"]:.1f}% · {int(worst_cross["LateOrders"])}/{int(worst_cross["TotalOrders"])} orders</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )

            # Insight 2: Ship Mode dengan Avg Shipping Time Terburuk (vs overall avg)
            with ic2:
                if len(mode_df) > 0:
                    worst_mode = mode_df.loc[mode_df['AvgTime'].idxmax()]
                    gap = worst_mode['AvgTime'] - avg_ship_time
                    st.markdown(
                        f'<div class="insight-card insight-worst">'
                        f'<div class="insight-icon">🐢</div>'
                        f'<div><div class="insight-label">Ship Mode Paling Lambat</div>'
                        f'<div class="insight-val">{worst_mode["__shipmode__"]} — {worst_mode["AvgTime"]} hari</div>'
                        f'<div style="font-size:11px;color:#555;">+{gap:.1f} hari vs avg · late rate {worst_mode["LateRate"]:.1f}%</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )

            # Insight 3: Kota dengan Late Rate Tertinggi
            with ic3:
                if len(city_all) > 0:
                    worst_city = city_all.loc[city_all['LateRate'].idxmax()]
                    st.markdown(
                        f'<div class="insight-card insight-worst">'
                        f'<div class="insight-icon">📍</div>'
                        f'<div><div class="insight-label">Kota Late Rate Tertinggi</div>'
                        f'<div class="insight-val">{worst_city["__city__"]} — {worst_city["LateRate"]:.1f}%</div>'
                        f'<div style="font-size:11px;color:#555;">{int(worst_city["LateOrders"])} late dari {int(worst_city["TotalOrders"])} orders · avg {worst_city["AvgTime"]} hari</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )

            st.markdown('<div style="margin-top:8px;"></div>', unsafe_allow_html=True)

            # ── ROW 1: [6|4] — Kiri: Mode Dist + Priority Chart / Kanan: Heatmap + Time + Value ──
            col1, col2 = st.columns([6, 4])

            with col1:
                # Ship Mode Distribution cards
                st.markdown('<div class="section-title">Ship Mode Distribution</div>', unsafe_allow_html=True)
                bars_html = '<div style="display:flex;flex-direction:column;gap:6px;margin-bottom:12px;">'
                for _, row in mode_df.iterrows():
                    mode  = row['__shipmode__']
                    pct   = row['Orders'] / total_ord * 100 if total_ord else 0
                    bar_w = int(pct)
                    color = mode_colors.get(mode, '#888')
                    late_cls = 'margin-bad' if row['LateRate'] > 30 else ('margin-warn' if row['LateRate'] > 15 else 'margin-good')
                    bars_html += (
                        f'<div style="background:white;border-radius:6px;padding:8px 12px;">'
                        f'<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">'
                        f'<span style="font-size:12px;font-weight:700;color:#111;">{mode}</span>'
                        f'<span style="font-size:11px;color:#111;">{row["Orders"]:,} &nbsp;'
                        f'<span class="margin-badge {late_cls}">late {row["LateRate"]}%</span></span>'
                        f'</div>'
                        f'<div style="background:#f0f2f6;border-radius:4px;height:7px;margin-bottom:3px;">'
                        f'<div style="background:{color};width:{bar_w}%;height:7px;border-radius:4px;"></div>'
                        f'</div>'
                        f'<div style="display:flex;justify-content:space-between;">'
                        f'<span style="font-size:11px;color:#888;">{pct:.1f}% · avg {row["AvgTime"]} hari</span>'
                        f'<span style="font-size:11px;font-weight:600;color:#111;">{fmt_val(row["Sales"])}</span>'
                        f'</div></div>'
                    )
                bars_html += '</div>'
                st.markdown(bars_html, unsafe_allow_html=True)

                # Order Priority vs Shipping Time (stacked langsung di bawah)
                st.markdown('<div class="section-title">Order Priority vs Shipping Time</div>', unsafe_allow_html=True)
                priority_order = ['Critical', 'High', 'Medium', 'Low']
                prio_df = df[df['__priority__'] != 'N/A'].groupby('__priority__').agg(
                    Orders=('__shiptime__', 'count'),
                    AvgTime=('__shiptime__', 'mean'),
                    LateCount=('__shiptime__', lambda x: (x > 5).sum())
                ).reset_index()
                prio_df['LateRate'] = (prio_df['LateCount'] / prio_df['Orders'] * 100).round(1)
                prio_df['AvgTime']  = prio_df['AvgTime'].round(2)
                prio_df['__priority__'] = pd.Categorical(prio_df['__priority__'], categories=priority_order, ordered=True)
                prio_df = prio_df.sort_values('__priority__')

                prio_colors = {'Critical': '#e74c3c', 'High': '#e67e22', 'Medium': '#2980b9', 'Low': '#27ae60'}
                bar_colors_p = [prio_colors.get(p, '#888') for p in prio_df['__priority__']]
                tips_prio = [
                    f"<b>{row['__priority__']}</b><br>Avg Shipping: {row['AvgTime']} hari<br>Orders: {row['Orders']:,}<br>Late Rate: {row['LateRate']}%"
                    for _, row in prio_df.iterrows()
                ]
                fig_prio = go.Figure()
                fig_prio.add_trace(go.Bar(
                    x=prio_df['__priority__'], y=prio_df['AvgTime'],
                    marker_color=bar_colors_p, width=0.5,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tips_prio,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                fig_prio.add_trace(go.Scatter(
                    x=prio_df['__priority__'], y=prio_df['LateRate'],
                    mode='lines+markers', yaxis='y2',
                    line=dict(color='#e74c3c', width=2), marker=dict(size=7, color='#e74c3c'),
                    hovertemplate='Late Rate: %{y:.1f}%<extra></extra>', showlegend=False
                ))
                fig_prio.update_layout(
                    height=220, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=10, r=50, t=5, b=30),
                    xaxis=dict(tickfont_size=10, tickfont_color='#111', showgrid=False),
                    yaxis=dict(title='Avg Hari', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0'),
                    yaxis2=dict(title='Late Rate %', overlaying='y', side='right',
                                tickfont_size=9, ticksuffix='%', showgrid=False),
                    showlegend=False, bargap=0.3
                )
                st.plotly_chart(fig_prio, use_container_width=True, config={'displayModeBar': False})

            with col2:
                # Heatmap Priority × Ship Mode
                st.markdown('<div class="section-title">Priority × Ship Mode Late Rate</div>', unsafe_allow_html=True)
                prio_order = ['Critical', 'High', 'Medium', 'Low']
                cross_pivot = cross_agg.pivot(index='__priority__', columns='__shipmode__', values='LateRate').fillna(0)
                cross_pivot = cross_pivot.reindex([p for p in prio_order if p in cross_pivot.index])
                hm_text_cross = [[f"{v:.0f}%" for v in row] for row in cross_pivot.values]
                hm_tip_cross  = [
                    [f"<b>{prio} × {mode}</b><br>Late Rate: {cross_pivot.loc[prio, mode]:.1f}%"
                     if mode in cross_pivot.columns else ""
                     for mode in cross_pivot.columns]
                    for prio in cross_pivot.index
                ]
                fig_cross = go.Figure(go.Heatmap(
                    z=cross_pivot.values, x=cross_pivot.columns.tolist(), y=cross_pivot.index.tolist(),
                    colorscale=[[0,'#eafaf1'],[0.5,'#fef9e7'],[1,'#e74c3c']],
                    text=hm_text_cross, texttemplate='%{text}', textfont=dict(size=11, color='#111'),
                    hovertemplate='%{customdata}<extra></extra>', customdata=hm_tip_cross,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    showscale=False, zmin=0, zmax=100
                ))
                fig_cross.update_layout(
                    height=195, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=5, r=5, t=5, b=55),
                    xaxis=dict(tickfont_size=9, tickangle=-20, side='bottom'),
                    yaxis=dict(tickfont_size=10, tickfont_color='#111', autorange='reversed')
                )
                st.plotly_chart(fig_cross, use_container_width=True, config={'displayModeBar': False})

                # Avg Shipping Time per Mode
                st.markdown('<div class="section-title">Avg Shipping Time per Mode</div>', unsafe_allow_html=True)
                mode_order_t   = mode_df.sort_values('AvgTime')
                bar_colors_mode= [mode_colors.get(m, '#888') for m in mode_order_t['__shipmode__']]
                tips_mode = [
                    f"<b>{row['__shipmode__']}</b><br>Avg: {row['AvgTime']} hari<br>Orders: {row['Orders']:,}<br>Late Rate: {row['LateRate']}%"
                    for _, row in mode_order_t.iterrows()
                ]
                fig_mode = go.Figure(go.Bar(
                    y=mode_order_t['__shipmode__'], x=mode_order_t['AvgTime'],
                    orientation='h', marker_color=bar_colors_mode, width=0.5,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tips_mode,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                fig_mode.add_vline(x=avg_ship_time, line_dash='dash', line_color='#111', line_width=1.5,
                                   annotation_text=f'Avg {avg_ship_time:.1f}d',
                                   annotation_position='top right', annotation_font_size=10)
                fig_mode.update_layout(
                    height=180, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=5, r=40, t=5, b=20),
                    xaxis=dict(title='Hari', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0'),
                    yaxis=dict(tickfont_size=10, tickfont_color='#111'),
                    showlegend=False
                )
                st.plotly_chart(fig_mode, use_container_width=True, config={'displayModeBar': False})

                # Avg Nilai Order per Mode
                st.markdown('<div class="section-title">Avg Nilai Order per Mode</div>', unsafe_allow_html=True)
                mode_sales_df = df.groupby('__shipmode__').agg(
                    AvgOrderVal=('__sales__', 'mean'),
                    TotalSales=('__sales__', 'sum'),
                    Orders=('__sales__', 'count')
                ).reset_index().sort_values('AvgOrderVal', ascending=False)
                tip_msv = [
                    f"<b>{row['__shipmode__']}</b><br>Avg Order Value: {fmt_val(row['AvgOrderVal'])}<br>Total Sales: {fmt_val(row['TotalSales'])}"
                    for _, row in mode_sales_df.iterrows()
                ]
                bar_clr_msv = [mode_colors.get(m, '#888') for m in mode_sales_df['__shipmode__']]
                fig_msv = go.Figure(go.Bar(
                    y=mode_sales_df['__shipmode__'], x=mode_sales_df['AvgOrderVal'],
                    orientation='h', marker_color=bar_clr_msv, width=0.45,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_msv,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[fmt_val(v) for v in mode_sales_df['AvgOrderVal']],
                    textposition='outside', textfont=dict(size=9, color='#111')
                ))
                fig_msv.update_layout(
                    height=170, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=5, r=85, t=5, b=10),
                    xaxis=dict(visible=False),
                    yaxis=dict(tickfont_size=10, tickfont_color='#111'),
                    showlegend=False
                )
                st.plotly_chart(fig_msv, use_container_width=True, config={'displayModeBar': False})

            st.markdown('<div style="margin-top:4px;"></div>', unsafe_allow_html=True)

            # ── ROW 2: Weekly Late Trend [6] + Shipping Time Distribution [4] ─
            col3, col4 = st.columns([6, 4])

            with col3:
                st.markdown(
                    '<div class="section-title" style="margin-bottom:2px;">Weekly Late Orders Trend</div>'
                    '<div style="font-size:11px;color:#111;margin-bottom:6px;">'
                    '<span style="color:#e74c3c;font-weight:700;">&#9646;</span> Above avg (buruk) &nbsp;'
                    '<span style="color:#27ae60;font-weight:700;">&#9646;</span> Below avg (baik)'
                    '</div>',
                    unsafe_allow_html=True
                )
                df_wk = df.copy()
                df_wk['__week__'] = df_wk['__date__'].dt.isocalendar().week.astype(int)
                weekly_late = df_wk.groupby('__week__').agg(
                    TotalOrders=('__shiptime__', 'count'),
                    LateOrders=('__shiptime__', lambda x: (x > 5).sum())
                ).reset_index()
                weekly_late['LateRate'] = (weekly_late['LateOrders'] / weekly_late['TotalOrders'] * 100).round(1)
                avg_late_orders = weekly_late['LateOrders'].mean()
                late_colors = ['#e74c3c' if v >= avg_late_orders else '#27ae60' for v in weekly_late['LateOrders']]
                tips_wl = [
                    f"<b>Week {int(row['__week__'])}</b><br>Late Orders: {int(row['LateOrders'])}<br>Total: {int(row['TotalOrders'])}<br>Late Rate: {row['LateRate']}%"
                    for _, row in weekly_late.iterrows()
                ]
                fig_wlate = go.Figure()
                fig_wlate.add_trace(go.Bar(
                    x=weekly_late['__week__'], y=weekly_late['LateOrders'],
                    marker_color=late_colors, width=0.7,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tips_wl,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                fig_wlate.add_trace(go.Scatter(
                    x=weekly_late['__week__'], y=[avg_late_orders] * len(weekly_late),
                    mode='lines', line=dict(color='#555', dash='dash', width=1.5),
                    showlegend=False, hoverinfo='skip'
                ))
                if len(weekly_late) >= 2:
                    z_late = np.polyfit(weekly_late['__week__'], weekly_late['LateOrders'], 1)
                    trend_late = np.poly1d(z_late)(weekly_late['__week__'])
                    fig_wlate.add_trace(go.Scatter(
                        x=weekly_late['__week__'], y=trend_late, mode='lines',
                        line=dict(color='#e74c3c' if z_late[0] > 0 else '#27ae60', width=2, dash='dot'),
                        showlegend=False, hoverinfo='skip', opacity=0.7
                    ))
                mid_wk = int(weekly_late['__week__'].median()) if len(weekly_late) else 26
                fig_wlate.update_layout(
                    height=260, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=50, r=10, t=5, b=30),
                    xaxis=dict(tickfont_size=9, tickfont_color='#111', dtick=10, showgrid=False, title='Week'),
                    yaxis=dict(title='Late Orders', tickfont_size=9, tickfont_color='#111', showgrid=True, gridcolor='#f0f0f0'),
                    showlegend=False,
                    annotations=[dict(
                        x=mid_wk, y=avg_late_orders,
                        text=f"<b>Avg: {avg_late_orders:.1f}</b>",
                        showarrow=False, font=dict(size=10, color='#111'),
                        bgcolor='rgba(255,255,255,0.8)', bordercolor='#bbb', borderwidth=1,
                        xanchor='center', yanchor='bottom'
                    )]
                )
                st.plotly_chart(fig_wlate, use_container_width=True, config={'displayModeBar': False})

            with col4:
                st.markdown(
                    '<div class="section-title" style="margin-bottom:2px;">Shipping Time Distribution</div>'
                    '<div style="font-size:11px;color:#111;margin-bottom:6px;">'
                    '<span style="color:#27ae60;font-weight:700;">&#9646;</span> On time (≤5 hari) &nbsp;'
                    '<span style="color:#e74c3c;font-weight:700;">&#9646;</span> Terlambat (&gt;5 hari)'
                    '</div>',
                    unsafe_allow_html=True
                )
                ship_dist = df['__shiptime__'].value_counts().sort_index().reset_index()
                ship_dist.columns = ['Days', 'Count']
                dist_colors = ['#e74c3c' if d > 5 else '#27ae60' for d in ship_dist['Days']]
                tips_dist = [
                    f"<b>{int(row['Days'])} hari</b><br>Orders: {int(row['Count'])}<br>{'⚠ Terlambat' if row['Days'] > 5 else '✓ On Time'}"
                    for _, row in ship_dist.iterrows()
                ]
                fig_dist = go.Figure(go.Bar(
                    x=ship_dist['Days'], y=ship_dist['Count'],
                    marker_color=dist_colors, width=0.6,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tips_dist,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                fig_dist.add_vline(x=5.5, line_dash='dash', line_color='#e74c3c', line_width=1.5,
                                   annotation_text='Batas 5 hari', annotation_position='top right',
                                   annotation_font_size=10, annotation_font_color='#e74c3c')
                fig_dist.update_layout(
                    height=260, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=50, r=10, t=5, b=30),
                    xaxis=dict(title='Hari Pengiriman', tickfont_size=10, tickfont_color='#111', dtick=1, showgrid=False),
                    yaxis=dict(title='Jumlah Order', tickfont_size=9, tickfont_color='#111', showgrid=True, gridcolor='#f0f0f0'),
                    showlegend=False
                )
                st.plotly_chart(fig_dist, use_container_width=True, config={'displayModeBar': False})

            st.markdown('<div style="margin-top:4px;"></div>', unsafe_allow_html=True)

            # ── ROW 3: Ship Mode per Category [6] + City Late Rate [6] ───────
            col5, col6 = st.columns([5, 5])

            with col5:
                st.markdown('<div class="section-title">Ship Mode per Category</div>', unsafe_allow_html=True)
                cat_mode = df[df['__category__'] != 'N/A'].groupby(['__category__', '__shipmode__']).size().reset_index(name='Count')
                cat_totals = cat_mode.groupby('__category__')['Count'].sum()
                cat_mode['Pct'] = cat_mode.apply(lambda r: r['Count'] / cat_totals[r['__category__']] * 100, axis=1).round(1)
                modes_uniq   = sorted(cat_mode['__shipmode__'].unique())
                mode_clr_map = {'Same Day': '#1a1a2e', 'Express Air': '#2980b9', 'Regular Air': '#27ae60', 'Delivery Truck': '#e67e22'}
                fig_catmode  = go.Figure()
                for mode in modes_uniq:
                    sub = cat_mode[cat_mode['__shipmode__'] == mode]
                    fig_catmode.add_trace(go.Bar(
                        name=mode, x=sub['__category__'], y=sub['Pct'],
                        marker_color=mode_clr_map.get(mode, '#888'),
                        hovertemplate=f'<b>{mode}</b><br>%{{x}}: %{{y:.1f}}%<extra></extra>',
                        hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                    ))
                n_cats_ship = cat_mode['__category__'].nunique()
                fig_catmode.update_layout(
                    barmode='stack', height=max(240, n_cats_ship * 28 + 80),
                    plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=10, r=10, t=5, b=65),
                    xaxis=dict(tickfont_size=9, tickfont_color='#111', showgrid=False, tickangle=-20),
                    yaxis=dict(tickfont_size=9, tickfont_color='#111', showgrid=True, gridcolor='#f0f0f0', ticksuffix='%'),
                    legend=dict(orientation='h', y=-0.32, font_size=10, font_color='#111', x=0.5, xanchor='center'),
                    bargap=0.25
                )
                st.plotly_chart(fig_catmode, use_container_width=True, config={'displayModeBar': False})

            with col6:
                if col_map.get('city', '(tidak dipakai)') != '(tidak dipakai)':
                    st.markdown(
                        '<div class="section-title" style="margin-bottom:2px;">Late Orders per Kota (Top 10)</div>'
                        '<div style="font-size:11px;color:#888;margin-bottom:6px;">Merah = di atas rata-rata · Hijau = di bawah rata-rata</div>',
                        unsafe_allow_html=True
                    )
                    city_ship = city_all.sort_values('LateRate', ascending=False).head(10)
                    avg_city_late = city_ship['LateRate'].mean()
                    city_bar_clr  = ['#e74c3c' if v >= avg_city_late else '#27ae60' for v in city_ship['LateRate']]
                    city_tips = [
                        f"<b>{row['__city__']}</b><br>Late Rate: {row['LateRate']}%<br>Late: {int(row['LateOrders'])} / {int(row['TotalOrders'])} orders<br>Avg: {row['AvgTime']} hari"
                        for _, row in city_ship.iterrows()
                    ]
                    fig_city_late = go.Figure(go.Bar(
                        y=city_ship['__city__'], x=city_ship['LateRate'],
                        orientation='h', marker_color=city_bar_clr, width=0.6,
                        hovertemplate='%{customdata}<extra></extra>', customdata=city_tips,
                        hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                        text=[f"{v}%" for v in city_ship['LateRate']],
                        textposition='outside', textfont=dict(size=9, color='#111')
                    ))
                    fig_city_late.add_vline(x=avg_city_late, line_dash='dash', line_color='#555', line_width=1.5,
                                            annotation_text=f'Avg {avg_city_late:.1f}%',
                                            annotation_font_size=9, annotation_font_color='#555')
                    fig_city_late.update_layout(
                        height=max(240, n_cats_ship * 28 + 80),
                        plot_bgcolor='white', paper_bgcolor='white',
                        margin=dict(l=10, r=50, t=5, b=30),
                        xaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0',
                                   range=[0, city_ship['LateRate'].max() * 1.35]),
                        yaxis=dict(tickfont_size=10, tickfont_color='#111', autorange='reversed'),
                        showlegend=False
                    )
                    st.plotly_chart(fig_city_late, use_container_width=True, config={'displayModeBar': False})

    elif dashboard_choice == "💸 Discount & Pricing Dashboard":
        # ═══════════════════════════════════════════════════════════════════
        # DASHBOARD 4 — Discount & Pricing Analysis
        # ═══════════════════════════════════════════════════════════════════
        has_disc = col_map.get('disc_pct', '(tidak dipakai)') != '(tidak dipakai)'
        has_total_disc = col_map.get('total_disc', '(tidak dipakai)') != '(tidak dipakai)'
        has_profit_before = col_map.get('profit_before', '(tidak dipakai)') != '(tidak dipakai)'

        if not has_disc:
            st.warning("⚠️ Kolom Discount % belum dipetakan. Silakan kembali ke Step 2 dan petakan kolom diskon terlebih dahulu.")
            if st.button("⬅️ Kembali ke Mapping Kolom"):
                st.session_state.step = 2
                st.rerun()
        else:
            # ── Discount KPI Cards ─────────────────────────────────────────────
            disc_level_map = {0.0: '0%', 0.05: '5%', 0.10: '10%', 0.15: '15%', 0.20: '20%'}
            df['__disc_label__'] = df['__disc_pct__'].map(lambda x: disc_level_map.get(round(x, 2), f"{x*100:.0f}%"))

            total_disc_given   = df['__total_disc__'].sum() if has_total_disc else 0
            avg_disc_pct       = df['__disc_pct__'].mean() * 100
            profit_before_sum  = df['__profit_before__'].sum() if has_profit_before else 0
            profit_after_sum   = df['__profit__'].sum()
            profit_erosion     = profit_before_sum - profit_after_sum if has_profit_before and profit_before_sum > 0 else 0
            margin_after       = (profit_after_sum / df['__sales__'].sum() * 100) if df['__sales__'].sum() > 0 else 0
            margin_before      = (profit_before_sum / (df['__sales__'].sum() + total_disc_given) * 100) if (df['__sales__'].sum() + total_disc_given) > 0 else 0

            k1, k2, k3, k4 = st.columns(4)
            def disc_kpi(col, label, value, sub=None, color='#111'):
                sub_html = f'<div style="font-size:12px;color:#888;margin-top:2px;">{sub}</div>' if sub else ''
                col.markdown(
                    f'<div class="metric-card">'
                    f'<div class="metric-label">{label}</div>'
                    f'<div class="metric-value" style="color:{color};">{value}</div>'
                    f'{sub_html}</div>',
                    unsafe_allow_html=True
                )
            with k1:
                disc_kpi(k1, "Total Diskon Diberikan", fmt_val(total_disc_given), sub="Nilai diskon yg dipotong dari harga retail")
            with k2:
                disc_kpi(k2, "Avg Discount Rate", f"{avg_disc_pct:.1f}%", sub="Rata-rata % diskon seluruh order")
            with k3:
                erosion_color = '#e74c3c' if profit_erosion > 0 else '#27ae60'
                disc_kpi(k3, "Profit Erosi Akibat Diskon", fmt_val(profit_erosion), sub="Profit Before − Gross Profit", color=erosion_color)
            with k4:
                margin_html = (
                    f'<div class="metric-card">'
                    f'<div class="metric-label">Margin Before vs After Disc</div>'
                    f'<div style="font-size:17px;font-weight:800;color:#111;line-height:1.3;">'
                    f'<span style="color:#27ae60;">{margin_before:.1f}%</span>'
                    f' <span style="font-size:13px;color:#bbb;">→</span> '
                    f'<span style="color:#e74c3c;">{margin_after:.1f}%</span>'
                    f'</div>'
                    f'<div style="font-size:12px;color:#888;margin-top:2px;">Before discount → After discount</div>'
                    f'</div>'
                )
                st.markdown(margin_html, unsafe_allow_html=True)

            st.markdown('<div style="margin-top:10px;"></div>', unsafe_allow_html=True)

            # ── Note Penting (3 cards) — BELOW KPI CARDS ───────────────────────
            if col_map.get('customer', '(tidak dipakai)') != '(tidak dipakai)':
                _cust_note = df[df['__customer__'] != 'N/A'].groupby('__customer__').agg(
                    AvgDisc=('__disc_pct__', 'mean'),
                    TotalProfit=('__profit__', 'sum'),
                    TotalSales=('__sales__', 'sum')
                ).reset_index()
                _cust_note['Margin'] = (_cust_note['TotalProfit'] / _cust_note['TotalSales'] * 100).round(1)
                _best_seg  = _cust_note.loc[_cust_note['Margin'].idxmax()] if len(_cust_note) > 0 else None
                _worst_seg = _cust_note.loc[_cust_note['AvgDisc'].idxmax()] if len(_cust_note) > 0 else None

                _cat_note = df[df['__category__'] != 'N/A'].groupby('__category__').agg(
                    ProfitBefore=('__profit_before__', 'sum'),
                    ProfitAfter=('__profit__', 'sum')
                ).reset_index() if has_profit_before else None
                if _cat_note is not None and len(_cat_note) > 0:
                    _cat_note['ErosionRatio'] = ((_cat_note['ProfitBefore'] - _cat_note['ProfitAfter']) / _cat_note['ProfitBefore'].replace(0, float('nan')) * 100).fillna(0).round(1)
                    _worst_cat = _cat_note.loc[_cat_note['ErosionRatio'].idxmax()]
                else:
                    _worst_cat = None

                _n1, _n2, _n3 = st.columns(3)
                if _best_seg is not None:
                    _n1.markdown(
                        f'<div class="insight-card insight-best">'
                        f'<div class="insight-icon">🏆</div>'
                        f'<div><div class="insight-label">Margin Tertinggi</div>'
                        f'<div class="insight-val">{_best_seg["__customer__"]}</div>'
                        f'<div style="font-size:11px;color:#555;">Margin {_best_seg["Margin"]:.1f}% · Disc {_best_seg["AvgDisc"]*100:.1f}%</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )
                if _worst_seg is not None:
                    _n2.markdown(
                        f'<div class="insight-card insight-worst">'
                        f'<div class="insight-icon">⚠️</div>'
                        f'<div><div class="insight-label">Diskon Terbesar</div>'
                        f'<div class="insight-val">{_worst_seg["__customer__"]}</div>'
                        f'<div style="font-size:11px;color:#555;">Avg disc {_worst_seg["AvgDisc"]*100:.1f}% · Margin {_worst_seg["Margin"]:.1f}%</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )
                if _worst_cat is not None:
                    _n3.markdown(
                        f'<div class="insight-card" style="background:#fff8e1;border-left:4px solid #e67e22;">'
                        f'<div class="insight-icon">🔥</div>'
                        f'<div><div class="insight-label" style="color:#e67e22;">Erosi Profit Tertinggi</div>'
                        f'<div class="insight-val">{_worst_cat["__category__"]}</div>'
                        f'<div style="font-size:11px;color:#555;">Erosi {_worst_cat["ErosionRatio"]:.1f}% dari Profit Before — prioritaskan review diskon di kategori ini</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )
                elif has_profit_before:
                    margin_drop = margin_before - margin_after
                    _n3.markdown(
                        f'<div class="insight-card" style="background:#fff8e1;border-left:4px solid #e67e22;">'
                        f'<div class="insight-icon">🔥</div>'
                        f'<div><div class="insight-label" style="color:#e67e22;">Dampak Diskon ke Margin</div>'
                        f'<div class="insight-val">−{margin_drop:.1f}pp</div>'
                        f'<div style="font-size:11px;color:#555;">Margin turun dari {margin_before:.1f}% → {margin_after:.1f}% setelah diskon diberikan</div>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )
                st.markdown('<div style="margin-top:10px;"></div>', unsafe_allow_html=True)

            # ── ROW 1: Discount Distribution Donut + Monthly Discount Trend ────
            col1, col2 = st.columns([4, 6])

            with col1:
                st.markdown('<div class="section-title">Distribusi Order per Level Diskon</div>', unsafe_allow_html=True)

                disc_order_dist = df.groupby('__disc_label__').agg(
                    Orders=('__sales__', 'count'),
                    TotalSales=('__sales__', 'sum')
                ).reset_index()
                disc_order_dist = disc_order_dist.sort_values('__disc_label__')

                disc_colors_donut = ['#2c3e50', '#2980b9', '#27ae60', '#e67e22', '#e74c3c']
                tip_donut = [
                    f"<b>Diskon {row['__disc_label__']}</b><br>Orders: {int(row['Orders']):,}<br>Sales: {fmt_val(row['TotalSales'])}"
                    for _, row in disc_order_dist.iterrows()
                ]
                fig_donut = go.Figure(go.Pie(
                    labels=disc_order_dist['__disc_label__'],
                    values=disc_order_dist['Orders'],
                    hole=0.55,
                    marker_colors=disc_colors_donut[:len(disc_order_dist)],
                    marker=dict(line=dict(color='white', width=2)),
                    hovertemplate='%{customdata}<extra></extra>',
                    customdata=tip_donut,
                    textinfo='label+percent',
                    textfont=dict(size=11, color='white'),
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                total_orders = disc_order_dist['Orders'].sum()
                fig_donut.update_layout(
                    height=260, margin=dict(l=10, r=10, t=10, b=10),
                    paper_bgcolor='white',
                    annotations=[dict(
                        text=f"<b>{total_orders:,}</b><br>Orders",
                        x=0.5, y=0.5, font=dict(size=14, color='#111'), showarrow=False
                    )],
                    showlegend=False
                )
                st.plotly_chart(fig_donut, use_container_width=True, config={'displayModeBar': False})

            with col2:
                st.markdown('<div class="section-title">Dampak Diskon terhadap Profit Margin per Bulan</div>', unsafe_allow_html=True)

                all_months_lbl = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
                monthly_impact = df.groupby('__month__').agg(
                    Sales=('__sales__', 'sum'),
                    Profit=('__profit__', 'sum'),
                    ProfitBefore=('__profit_before__', 'sum'),
                    TotalDisc=('__total_disc__', 'sum'),
                ).reset_index()
                monthly_impact['GrossSales'] = monthly_impact['Sales'] + monthly_impact['TotalDisc']
                monthly_impact['MarginAfter']  = (monthly_impact['Profit'] / monthly_impact['Sales'] * 100).fillna(0)
                monthly_impact['MarginBefore'] = (monthly_impact['ProfitBefore'] / monthly_impact['GrossSales'] * 100).fillna(0) if has_profit_before else monthly_impact['MarginAfter']
                monthly_impact['MonthName'] = monthly_impact['__month__'].apply(lambda x: all_months_lbl[x-1])

                tip_mb = [
                    f"<b>{row['MonthName']}</b><br>Margin Before: {row['MarginBefore']:.1f}%<br>Margin After: {row['MarginAfter']:.1f}%<br>Selisih: {row['MarginBefore']-row['MarginAfter']:.1f}pp"
                    for _, row in monthly_impact.iterrows()
                ]
                fig_impact = go.Figure()
                fig_impact.add_trace(go.Bar(
                    name='Margin Before Disc', x=monthly_impact['MonthName'], y=monthly_impact['MarginBefore'],
                    marker_color='#2980b9', opacity=0.7,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_mb,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                fig_impact.add_trace(go.Bar(
                    name='Margin After Disc', x=monthly_impact['MonthName'], y=monthly_impact['MarginAfter'],
                    marker_color='#e74c3c', opacity=0.85,
                    hoverinfo='skip'
                ))
                avg_after = monthly_impact['MarginAfter'].mean()
                fig_impact.add_hline(
                    y=avg_after, line_dash='dash', line_color='#111', line_width=1.5,
                )
                fig_impact.update_layout(
                    barmode='overlay', height=260,
                    plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=40, r=10, t=10, b=50),
                    xaxis=dict(tickfont_size=10, showgrid=False),
                    yaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0'),
                    legend=dict(orientation='h', y=-0.3, font_size=10, x=0.5, xanchor='center',
                                font_color='#111'),
                    bargap=0.25,
                    annotations=[dict(
                        x=0.5, y=-0.28, xref='paper', yref='paper',
                        text=f"<b>— Avg After Disc: {avg_after:.1f}%</b>",
                        showarrow=False, font=dict(size=10, color='#111'),
                        xanchor='center'
                    )]
                )
                st.plotly_chart(fig_impact, use_container_width=True, config={'displayModeBar': False})

            # ── ROW 2a: Category Discount Frequency + Profit Before vs After per Kategori ─
            col3, col4 = st.columns([5, 5])

            # Compute cat_profit_cmp once (shared by col4 and ROW 2b)
            cat_profit_cmp = df[df['__category__'] != 'N/A'].groupby('__category__').agg(
                ProfitBefore=('__profit_before__', 'sum'),
                ProfitAfter=('__profit__', 'sum'),
                TotalDisc=('__total_disc__', 'sum'),
                TotalSales=('__sales__', 'sum')
            ).reset_index().sort_values('ProfitBefore', ascending=False)
            cat_profit_cmp['ErosionRatio'] = ((cat_profit_cmp['ProfitBefore'] - cat_profit_cmp['ProfitAfter']) / cat_profit_cmp['ProfitBefore'].replace(0, float('nan')) * 100).fillna(0).round(1)
            cat_profit_cmp['IsNegative'] = cat_profit_cmp['ProfitAfter'] < 0

            with col3:
                st.markdown('<div class="section-title">Kategori yang Paling Sering Kena Diskon</div>', unsafe_allow_html=True)

                cat_disc_freq = df[df['__category__'] != 'N/A'].copy()
                cat_disc_freq['HasDiscount'] = (cat_disc_freq['__disc_pct__'] > 0).astype(int)
                cat_disc_agg = cat_disc_freq.groupby('__category__').agg(
                    TotalOrders=('HasDiscount', 'count'),
                    DiscountedOrders=('HasDiscount', 'sum'),
                    AvgDisc=('__disc_pct__', 'mean'),
                    TotalDiscVal=('__total_disc__', 'sum')
                ).reset_index()
                cat_disc_agg['DiscFreq'] = (cat_disc_agg['DiscountedOrders'] / cat_disc_agg['TotalOrders'] * 100).round(1)
                cat_disc_agg = cat_disc_agg.sort_values('DiscFreq', ascending=True)

                tip_freq = [
                    f"<b>{row['__category__']}</b><br>Disc Frequency: {row['DiscFreq']:.1f}%<br>Avg Discount: {row['AvgDisc']*100:.1f}%<br>Total Disc Value: {fmt_val(row['TotalDiscVal'])}<br>Discounted Orders: {int(row['DiscountedOrders']):,} / {int(row['TotalOrders']):,}"
                    for _, row in cat_disc_agg.iterrows()
                ]
                median_val = cat_disc_agg['DiscFreq'].median()
                bar_colors_freq = ['#e74c3c' if v >= median_val else '#2980b9' for v in cat_disc_agg['DiscFreq']]
                fig_freq = go.Figure(go.Bar(
                    x=cat_disc_agg['DiscFreq'], y=cat_disc_agg['__category__'],
                    orientation='h', marker_color=bar_colors_freq,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_freq,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[f"{v:.1f}%" for v in cat_disc_agg['DiscFreq']],
                    textposition='outside', textfont=dict(size=10, color='#111')
                ))
                fig_freq.add_vline(x=median_val, line_dash='dash', line_color='#555', line_width=1.5)
                disc_freq_h = max(180, len(cat_disc_agg) * 36 + 50)
                fig_freq.update_layout(
                    height=disc_freq_h, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=10, r=60, t=10, b=10),
                    xaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0', range=[0, cat_disc_agg['DiscFreq'].max() * 1.25]),
                    yaxis=dict(tickfont_size=10, tickfont_color='#111', showgrid=False),
                    showlegend=False,
                )
                st.plotly_chart(fig_freq, use_container_width=True, config={'displayModeBar': False})
                st.markdown(
                    f'<div style="text-align:center;font-size:11px;color:#555;margin-top:-8px;">'
                    f'<span style="display:inline-block;width:12px;height:12px;background:#e74c3c;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Di atas median ({median_val:.1f}%)&nbsp;&nbsp;&nbsp;'
                    f'<span style="display:inline-block;width:12px;height:12px;background:#2980b9;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Di bawah median ({median_val:.1f}%)&nbsp;&nbsp;&nbsp;'
                    f'<span style="color:#555;">— Median: {median_val:.1f}%</span>'
                    f'</div>',
                    unsafe_allow_html=True
                )

            with col4:
                st.markdown('<div class="section-title">Profit Before vs After Discount per Kategori</div>', unsafe_allow_html=True)

                cats_pba  = cat_profit_cmp['__category__'].tolist()
                tip_pba = [
                    f"<b>{r['__category__']}</b><br>Profit Before: {fmt_val(r['ProfitBefore'])}<br>Profit After: {fmt_val(r['ProfitAfter'])}<br>"
                    f"Erosi: {fmt_val(r['ProfitBefore']-r['ProfitAfter'])} ({r['ErosionRatio']:.1f}%)"
                    + ("<br><span style='color:#e74c3c;'>⚠ Profit Negatif!</span>" if r['IsNegative'] else "")
                    for _, r in cat_profit_cmp.iterrows()
                ]

                fig_pba = go.Figure()
                fig_pba.add_trace(go.Bar(
                    name='Before Discount', x=cats_pba, y=cat_profit_cmp['ProfitBefore'],
                    marker_color='#2980b9',
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_pba,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                after_colors = ['#e74c3c' if neg else '#27ae60' for neg in cat_profit_cmp['IsNegative']]
                fig_pba.add_trace(go.Bar(
                    name='After Discount', x=cats_pba, y=cat_profit_cmp['ProfitAfter'],
                    marker_color=after_colors,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_pba,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111'))
                ))
                pba_h = max(180, len(cat_profit_cmp) * 36 + 60)
                fig_pba.update_layout(
                    barmode='group', height=pba_h,
                    plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=60, r=10, t=10, b=40),
                    xaxis=dict(tickfont_size=9, showgrid=False, tickangle=-15, tickfont_color='#111'),
                    yaxis=dict(
                        tickfont_size=9, showgrid=True, gridcolor='#f0f0f0',
                        tickvals=[i * cat_profit_cmp['ProfitBefore'].max() / 4 for i in range(5)],
                        ticktext=[fmt_val(i * cat_profit_cmp['ProfitBefore'].max() / 4) for i in range(5)]
                    ),
                    legend=dict(orientation='h', y=-0.22, font_size=10, x=0.5, xanchor='center'),
                    bargap=0.25, bargroupgap=0.08
                )
                st.plotly_chart(fig_pba, use_container_width=True, config={'displayModeBar': False})

            # ── ROW 2b: Rasio Erosi Profit (full width split evenly) ─────────
            st.markdown('<div style="margin-top:4px;"></div>', unsafe_allow_html=True)
            col3b, col4b = st.columns([5, 5])

            with col3b:
                st.markdown('<div class="section-title">Rasio Erosi Profit per Kategori (%)</div>', unsafe_allow_html=True)
                er_sorted = cat_profit_cmp.sort_values('ErosionRatio', ascending=True)
                med_er = cat_profit_cmp['ErosionRatio'].median()
                er_colors = ['#e74c3c' if v > med_er else '#2980b9' for v in er_sorted['ErosionRatio']]
                er_tips = [
                    f"<b>{r['__category__']}</b><br>Erosi: {r['ErosionRatio']:.1f}% dari Profit Before<br>Erosi Value: {fmt_val(r['ProfitBefore']-r['ProfitAfter'])}"
                    for _, r in er_sorted.iterrows()
                ]
                fig_er = go.Figure(go.Bar(
                    y=er_sorted['__category__'], x=er_sorted['ErosionRatio'],
                    orientation='h', marker_color=er_colors, width=0.5,
                    hovertemplate='%{customdata}<extra></extra>', customdata=er_tips,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[f"{v:.1f}%" for v in er_sorted['ErosionRatio']],
                    textposition='outside', textfont=dict(size=9, color='#111')
                ))
                fig_er.add_vline(x=med_er, line_dash='dash', line_color='#555', line_width=1.5)
                er_h = max(180, len(er_sorted) * 34 + 30)
                er_max = er_sorted['ErosionRatio'].max()
                fig_er.update_layout(
                    height=er_h, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=10, r=55, t=5, b=10),
                    xaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0',
                               range=[0, er_max + (er_max * 0.18)]),
                    yaxis=dict(tickfont_size=9, tickfont_color='#111'),
                    showlegend=False
                )
                st.plotly_chart(fig_er, use_container_width=True, config={'displayModeBar': False})
                st.markdown(
                    f'<div style="text-align:center;font-size:11px;color:#555;margin-top:-8px;">'
                    f'<span style="display:inline-block;width:12px;height:12px;background:#e74c3c;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Di atas median ({med_er:.1f}%)&nbsp;&nbsp;&nbsp;'
                    f'<span style="display:inline-block;width:12px;height:12px;background:#2980b9;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Di bawah median ({med_er:.1f}%)&nbsp;&nbsp;&nbsp;'
                    f'<span style="color:#555;">— Median: {med_er:.1f}%</span>'
                    f'</div>',
                    unsafe_allow_html=True
                )

            with col4b:
                st.markdown(
                    '<div class="section-title" style="margin-bottom:2px;">Top 10 Produk Paling Sering Didiskon Besar</div>'
                    '<div style="font-size:11px;color:#888;margin-bottom:6px;">'
                    'Produk dengan avg diskon tertinggi &amp; dampaknya ke margin</div>',
                    unsafe_allow_html=True
                )
                prod_disc_2b = df[df['__disc_pct__'] > 0].groupby(['__product__', '__category__']).agg(
                    AvgDisc=('__disc_pct__', 'mean'),
                    TotalDiscVal=('__total_disc__', 'sum'),
                    Orders=('__disc_pct__', 'count'),
                    TotalProfit=('__profit__', 'sum'),
                    TotalSales=('__sales__', 'sum')
                ).reset_index()
                prod_disc_2b['AvgMargin'] = (prod_disc_2b['TotalProfit'] / prod_disc_2b['TotalSales'] * 100).fillna(0).round(1)
                prod_disc_2b = prod_disc_2b.sort_values('AvgDisc', ascending=False).head(10)

                rows_html_2b = ""
                for _, r in prod_disc_2b.iterrows():
                    pname    = r['__product__'][:24] + '…' if len(r['__product__']) > 24 else r['__product__']
                    mgn_cls  = 'margin-good' if r['AvgMargin'] >= 30 else ('margin-warn' if r['AvgMargin'] >= 15 else 'margin-bad')
                    neg_flag = ' ⚠️' if r['TotalProfit'] < 0 else ''
                    rows_html_2b += (
                        f"<tr>"
                        f"<td>{pname}{neg_flag}</td>"
                        f"<td style='font-weight:700;color:#e74c3c;'>{r['AvgDisc']*100:.0f}%</td>"
                        f"<td>{fmt_val(r['TotalDiscVal'])}</td>"
                        f"<td><span class='margin-badge {mgn_cls}'>{r['AvgMargin']:.1f}%</span></td>"
                        f"<td>{int(r['Orders'])}</td>"
                        f"</tr>"
                    )
                st.markdown(
                    f'<table class="top5-table"><thead><tr>'
                    f'<th>Produk</th><th>Avg Disc</th><th>Total Disc Val</th><th>Margin</th><th>Orders</th>'
                    f'</tr></thead><tbody>{rows_html_2b}</tbody></table>',
                    unsafe_allow_html=True
                )

            # ── Alert: Produk dengan Profit Negatif (NEW) ────────────────────
            neg_profit_prods = df[df['__profit__'] < 0].groupby(['__product__', '__category__']).agg(
                Orders=('__profit__', 'count'),
                TotalProfit=('__profit__', 'sum'),
                TotalSales=('__sales__', 'sum'),
                AvgDisc=('__disc_pct__', 'mean')
            ).reset_index()
            if len(neg_profit_prods) > 0:
                neg_profit_prods = neg_profit_prods.sort_values('TotalProfit')
                alert_rows = ""
                for _, r in neg_profit_prods.head(5).iterrows():
                    alert_rows += (
                        f"<tr>"
                        f"<td>⚠️ {r['__product__'][:30]}</td>"
                        f"<td>{r['__category__']}</td>"
                        f"<td style='color:#e74c3c;font-weight:700;'>{fmt_val(r['TotalProfit'])}</td>"
                        f"<td>{r['AvgDisc']*100:.0f}%</td>"
                        f"<td>{int(r['Orders']):,}</td>"
                        f"</tr>"
                    )
                st.markdown(
                    f'<div style="background:#fdf2f2;border-left:4px solid #e74c3c;border-radius:8px;padding:10px 14px;margin-bottom:10px;">'
                    f'<div style="font-size:13px;font-weight:700;color:#e74c3c;margin-bottom:6px;">🚨 Alert: {len(neg_profit_prods)} Produk dengan Gross Profit Negatif Akibat Diskon</div>'
                    f'<table class="top5-table"><thead><tr><th>Produk</th><th>Kategori</th><th>Total Profit</th><th>Avg Diskon</th><th>Orders</th></tr></thead>'
                    f'<tbody>{alert_rows}</tbody></table>'
                    f'</div>',
                    unsafe_allow_html=True
                )

            # ── ROW 3: Discount Level vs Profit Margin + Volume vs Diskon Analysis ─
            col5, col6 = st.columns([5, 5])

            with col5:
                st.markdown('<div class="section-title">Profit Margin per Level Diskon</div>', unsafe_allow_html=True)

                lvl_agg = df.groupby('__disc_label__').agg(
                    AvgMargin=('__profit__', lambda x: (x.sum() / df.loc[x.index, '__sales__'].sum() * 100) if df.loc[x.index, '__sales__'].sum() > 0 else 0),
                    TotalSales=('__sales__', 'sum'),
                    Orders=('__sales__', 'count')
                ).reset_index().sort_values('__disc_label__')

                disc_clr_lvl = ['#2c3e50','#2980b9','#27ae60','#e67e22','#e74c3c']
                tip_lvl = [
                    f"<b>Diskon {row['__disc_label__']}</b><br>Avg Margin: {row['AvgMargin']:.1f}%<br>Total Sales: {fmt_val(row['TotalSales'])}<br>Orders: {int(row['Orders']):,}"
                    for _, row in lvl_agg.iterrows()
                ]
                fig_lvl = go.Figure()
                fig_lvl.add_trace(go.Bar(
                    x=lvl_agg['__disc_label__'], y=lvl_agg['AvgMargin'],
                    marker_color=disc_clr_lvl[:len(lvl_agg)],
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_lvl,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[f"{v:.1f}%" for v in lvl_agg['AvgMargin']],
                    textposition='outside', textfont_size=10
                ))
                fig_lvl.update_layout(
                    height=240, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=40, r=10, t=20, b=30),
                    xaxis=dict(title='Level Diskon', tickfont_size=10, showgrid=False),
                    yaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0',
                               range=[0, lvl_agg['AvgMargin'].max() * 1.3]),
                    showlegend=False
                )
                st.plotly_chart(fig_lvl, use_container_width=True, config={'displayModeBar': False})

            with col6:
                st.markdown(
                    '<div class="section-title" style="margin-bottom:2px;">Apakah Diskon Mendorong Volume?</div>'
                    '<div style="font-size:11px;color:#888;margin-bottom:6px;">'
                    'Perbandingan avg qty per order di setiap level diskon</div>',
                    unsafe_allow_html=True
                )
                vol_agg = df.groupby('__disc_label__').agg(
                    AvgQty=('__qty__', 'mean'),
                    TotalQty=('__qty__', 'sum'),
                    Orders=('__qty__', 'count'),
                    AvgMargin=('__profit__', lambda x: (x.sum() / df.loc[x.index, '__sales__'].sum() * 100) if df.loc[x.index, '__sales__'].sum() > 0 else 0)
                ).reset_index().sort_values('__disc_label__')

                tip_vol = [
                    f"<b>Diskon {row['__disc_label__']}</b><br>Avg Qty/Order: {row['AvgQty']:.1f} unit<br>Total Qty: {int(row['TotalQty']):,}<br>Orders: {int(row['Orders']):,}<br>Avg Margin: {row['AvgMargin']:.1f}%"
                    for _, row in vol_agg.iterrows()
                ]
                bar_clr_vol = disc_clr_lvl[:len(vol_agg)]
                fig_vol = make_subplots(specs=[[{"secondary_y": True}]])
                fig_vol.add_trace(go.Bar(
                    x=vol_agg['__disc_label__'], y=vol_agg['AvgQty'],
                    marker_color=bar_clr_vol, name='Avg Qty/Order', width=0.5,
                    hovertemplate='%{customdata}<extra></extra>', customdata=tip_vol,
                    hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                    text=[f"{v:.1f}" for v in vol_agg['AvgQty']],
                    textposition='outside', textfont=dict(size=10)
                ), secondary_y=False)
                fig_vol.add_trace(go.Scatter(
                    x=vol_agg['__disc_label__'], y=vol_agg['AvgMargin'],
                    mode='lines+markers', name='Avg Margin %',
                    line=dict(color='#e74c3c', width=2),
                    marker=dict(size=7, color='#e74c3c'),
                    hovertemplate='Margin: %{y:.1f}%<extra></extra>'
                ), secondary_y=True)
                fig_vol.update_layout(
                    height=240, plot_bgcolor='white', paper_bgcolor='white',
                    margin=dict(l=40, r=50, t=20, b=40),
                    xaxis=dict(title='Level Diskon', tickfont_size=10, showgrid=False),
                    legend=dict(orientation='h', y=-0.25, font_size=10, x=0.5, xanchor='center'),
                    bargap=0.3
                )
                fig_vol.update_yaxes(title_text='Avg Qty / Order', tickfont_size=9, showgrid=True, gridcolor='#f0f0f0', secondary_y=False)
                fig_vol.update_yaxes(title_text='Margin %', tickfont_size=9, ticksuffix='%', showgrid=False, secondary_y=True)
                st.plotly_chart(fig_vol, use_container_width=True, config={'displayModeBar': False})

            # ── ROW 4: Customer Type vs Diskon ───────────────────────────────
            if col_map.get('customer', '(tidak dipakai)') != '(tidak dipakai)':
                st.markdown('<div style="margin-top:6px;"></div>', unsafe_allow_html=True)
                col9, col10, col11 = st.columns([4, 3, 3])

                cust_disc = df[df['__customer__'] != 'N/A'].groupby('__customer__').agg(
                    AvgDisc     =('__disc_pct__', 'mean'),
                    TotalDiscVal=('__total_disc__', 'sum'),
                    TotalSales  =('__sales__', 'sum'),
                    TotalProfit =('__profit__', 'sum'),
                    Orders      =('__sales__', 'count'),
                    DiscOrders  =('__disc_pct__', lambda x: (x > 0).sum())
                ).reset_index()
                cust_disc['Margin']    = (cust_disc['TotalProfit'] / cust_disc['TotalSales'] * 100).round(1)
                cust_disc['DiscFreq']  = (cust_disc['DiscOrders'] / cust_disc['Orders'] * 100).round(1)
                cust_disc['DiscShare'] = (cust_disc['TotalDiscVal'] / cust_disc['TotalSales'] * 100).round(1)
                cust_disc = cust_disc.sort_values('AvgDisc', ascending=False)

                cust_pal = ['#1a1a2e','#2980b9','#27ae60','#e67e22','#e74c3c']

                with col9:
                    st.markdown('<div class="section-title">Customer Type vs Avg Diskon & Margin</div>', unsafe_allow_html=True)
                    tip_cd = [
                        f"<b>{r['__customer__']}</b><br>Avg Disc: {r['AvgDisc']*100:.1f}%<br>Disc Freq: {r['DiscFreq']:.1f}%<br>Total Disc Val: {fmt_val(r['TotalDiscVal'])}<br>Margin Setelah: {r['Margin']:.1f}%"
                        for _, r in cust_disc.iterrows()
                    ]
                    fig_cd = make_subplots(specs=[[{"secondary_y": True}]])
                    fig_cd.add_trace(go.Bar(
                        x=cust_disc['__customer__'], y=cust_disc['AvgDisc'] * 100,
                        name='Avg Diskon %', marker_color=cust_pal[:len(cust_disc)], width=0.45,
                        hovertemplate='%{customdata}<extra></extra>', customdata=tip_cd,
                        hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                        text=[f"{v*100:.1f}%" for v in cust_disc['AvgDisc']],
                        textposition='outside', textfont=dict(size=9, color='#111')
                    ), secondary_y=False)
                    fig_cd.add_trace(go.Scatter(
                        x=cust_disc['__customer__'], y=cust_disc['Margin'],
                        mode='lines+markers', name='Margin %',
                        line=dict(color='#e74c3c', width=2),
                        marker=dict(size=7, color='#e74c3c'),
                        hovertemplate='Margin: %{y:.1f}%<extra></extra>'
                    ), secondary_y=True)
                    fig_cd.update_layout(
                        height=250, plot_bgcolor='white', paper_bgcolor='white',
                        margin=dict(l=40, r=50, t=20, b=50),
                        xaxis=dict(tickfont_size=9, tickfont_color='#111', tickangle=-15, showgrid=False),
                        legend=dict(orientation='h', y=-0.3, font_size=10, x=0.5, xanchor='center', font_color='#111'),
                        bargap=0.3
                    )
                    fig_cd.update_yaxes(title_text='Avg Disc %', ticksuffix='%', tickfont_size=9, tickfont_color='#111',
                                        showgrid=True, gridcolor='#f0f0f0', secondary_y=False)
                    fig_cd.update_yaxes(title_text='Margin %', ticksuffix='%', tickfont_size=9, tickfont_color='#111',
                                        showgrid=False, secondary_y=True)
                    st.plotly_chart(fig_cd, use_container_width=True, config={'displayModeBar': False})

                with col10:
                    st.markdown('<div class="section-title">Frekuensi Diskon per Segment</div>', unsafe_allow_html=True)
                    freq_colors = ['#e74c3c' if v >= cust_disc['DiscFreq'].mean() else '#2980b9' for v in cust_disc['DiscFreq']]
                    tip_freq_c = [
                        f"<b>{r['__customer__']}</b><br>Disc Freq: {r['DiscFreq']:.1f}%<br>Discounted Orders: {int(r['DiscOrders'])}/{int(r['Orders'])}"
                        for _, r in cust_disc.iterrows()
                    ]
                    fig_cfreq = go.Figure(go.Bar(
                        y=cust_disc['__customer__'], x=cust_disc['DiscFreq'],
                        orientation='h', marker_color=freq_colors, width=0.5,
                        hovertemplate='%{customdata}<extra></extra>', customdata=tip_freq_c,
                        hoverlabel=dict(bgcolor='white', bordercolor='#ccc', font=dict(size=11, color='#111')),
                        text=[f"{v:.1f}%" for v in cust_disc['DiscFreq']],
                        textposition='outside', textfont=dict(size=9, color='#111')
                    ))
                    avg_freq = cust_disc['DiscFreq'].mean()
                    fig_cfreq.add_vline(x=avg_freq, line_dash='dash', line_color='#555', line_width=1.5,
                                        annotation_text=f'Avg {avg_freq:.1f}%', annotation_font_size=9)
                    fig_cfreq.update_layout(
                        height=250, plot_bgcolor='white', paper_bgcolor='white',
                        margin=dict(l=5, r=60, t=10, b=30),
                        xaxis=dict(ticksuffix='%', tickfont_size=9, showgrid=True,
                                   gridcolor='#f0f0f0', range=[0, cust_disc['DiscFreq'].max() * 1.3]),
                        yaxis=dict(tickfont_size=10, tickfont_color='#111'),
                        showlegend=False
                    )
                    st.plotly_chart(fig_cfreq, use_container_width=True, config={'displayModeBar': False})

                with col11:
                    st.markdown('<div class="section-title">Ringkasan Diskon per Segment</div>', unsafe_allow_html=True)
                    rows_cust = ""
                    for i, (_, r) in enumerate(cust_disc.iterrows()):
                        mgn_cls  = 'margin-good' if r['Margin'] >= 30 else ('margin-warn' if r['Margin'] >= 15 else 'margin-bad')
                        dot_color= cust_pal[i % len(cust_pal)]
                        rows_cust += (
                            f"<tr>"
                            f"<td><span style='color:{dot_color};font-size:10px;'>●</span> {r['__customer__']}</td>"
                            f"<td style='text-align:center;font-weight:700;color:#e67e22;'>{r['AvgDisc']*100:.1f}%</td>"
                            f"<td style='text-align:center;'>{fmt_val(r['TotalDiscVal'])}</td>"
                            f"<td style='text-align:center;'><span class='margin-badge {mgn_cls}'>{r['Margin']:.1f}%</span></td>"
                            f"</tr>"
                        )
                    st.markdown(
                        f'<table class="top5-table"><thead><tr>'
                        f'<th>Segment</th><th style="text-align:center;">Avg Disc</th>'
                        f'<th style="text-align:center;">Total Disc Val</th><th style="text-align:center;">Margin</th>'
                        f'</tr></thead><tbody>{rows_cust}</tbody></table>',
                        unsafe_allow_html=True
                    )

    st.markdown("<br><div style='text-align:center;color:#bbb;font-size:11px;'>Sales Dashboard • Gilang Hadi Ramadhan</div>", unsafe_allow_html=True)

