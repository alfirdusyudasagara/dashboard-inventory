import streamlit as st
import pandas as pd
import io
import plotly.graph_objects as go

st.set_page_config(page_title="DISCONTINUE NASIONAL", layout="wide")
st.markdown("""
<style>
.stApp { background-color: #F4F5F7; }
section[data-testid="stSidebar"] { background-color: white; border-right: 1px solid #EEEEEE; }
.top-logo { display:flex; align-items:center; gap:14px; padding: 10px 4px 14px 4px; }
.azko-logo{font-family:Poppins,'Arial Black',sans-serif; font-size:44px; font-weight:900; color:#E30613; line-height:1; letter-spacing:-1px; text-transform:none; background: linear-gradient(90deg,#E30613,#FF4D4D); -webkit-background-clip:text; -webkit-text-fill-color:#E30613; }
.top-company{margin-top:8px; font-size:15px; color:#888; font-weight:600; }
.banner { background: linear-gradient(135deg, #E30613 0%, #B3000F 55%, #7A000A 100%); color:white; border-radius:20px; padding:24px 28px; display:flex; gap:20px; align-items:center; flex-wrap:wrap; box-shadow: 0 12px 30px rgba(227,6,19,0.28); margin-bottom:10px; border:1px solid rgba(255,255,255,0.15); }
.banner-title { font-size:34px; font-weight:900; line-height:1; letter-spacing:1px; }
.banner-sub { font-size:14px; letter-spacing:6px; font-weight:700; opacity:0.95; margin-top:6px; }
.banner-update { display:inline-block; margin-top:10px; background:rgba(255,255,255,0.18); border:1px solid rgba(255,255,255,0.35); padding:5px 12px; border-radius:999px; font-size:12px; font-weight:700; letter-spacing:0.3px; }
.banner-item { background:rgba(255,255,255,0.12); border:1px solid rgba(255,255,255,0.18); border-radius:14px; padding:12px 16px; min-width:150px; backdrop-filter: blur(4px); }
.banner-label { font-size:11px; opacity:0.9; letter-spacing:1px; font-weight:700; }
.banner-value { font-size:16px; font-weight:800; margin-top:4px; }
.status-row { display:flex; justify-content:space-between; font-size:12px; color:#666; margin:8px 4px 14px 4px; }
.dot { color:#00B67A; font-size:16px; }
.section-header { background: linear-gradient(90deg,#E30613,#C4000F); color:white; font-weight:800; font-size:15px; letter-spacing:0.5px; padding:12px 18px; border-radius:14px 14px 0px 0px; margin-top:20px; box-shadow: 0 4px 12px rgba(227,6,19,0.18); }
.section-body { background:white; border-radius:0px 0px 16px 16px; padding:18px; box-shadow:0 4px 16px rgba(0,0,0,0.06); border:1px solid #EEEEEE; border-top:none; }
.kpi-red { background: linear-gradient(135deg,#E30613,#FF3B30); color:white; border-radius:18px; padding:20px; min-height:115px; box-shadow:0 8px 20px rgba(227,6,19,0.25); }
.kpi-teal { background: linear-gradient(135deg,#0E9A8B,#12C2A8); color:white; border-radius:18px; padding:20px; min-height:115px; box-shadow:0 8px 20px rgba(14,154,139,0.25); }
.kpi-purple { background: linear-gradient(135deg,#8E24C9,#B04DFF); color:white; border-radius:18px; padding:20px; min-height:115px; box-shadow:0 8px 20px rgba(142,36,201,0.25); }
.kpi-label2 { font-size:12px; font-weight:800; letter-spacing:1px; opacity:0.95; }
.kpi-value2 { font-size:24px; font-weight:900; margin-top:14px; }
.penurunan-card { background: linear-gradient(135deg,#1A1A1A,#333); color:white; border-radius:16px; padding:16px 20px; margin-top:12px; box-shadow:0 6px 16px rgba(0,0,0,0.2); }
.penurunan-card b { color:#FF6B6B; }
</style>
""", unsafe_allow_html=True)
st.markdown("""<div class="top-logo"><div class="azko-logo"><span style="font-size:60px;letter-spacing:1px">az</span><span style="font-size:34px;vertical-align:middle">•</span>KO</div><div class="top-company">PT. Aspirasi Hidup Indonesia, Tbk</div></div>""", unsafe_allow_html=True)

FILTERS = ["Periode", "GM", "AM", "Store", "Territory", "City", "World", "Dept Group", "Batch"]
MONTH_ID = {1:"Januari",2:"Februari",3:"Maret",4:"April",5:"Mei",6:"Juni",7:"Juli",8:"Agustus",9:"September",10:"Oktober",11:"November",12:"Desember"}

def fmt_rp(x):
    return "Rp " + f"{float(x):,.0f}".replace(",", ".")
def fmt_num(x):
    return f"{float(x):,.0f}".replace(",", ".")
def fmt_pct(x):
    if pd.isna(x):
        return "-"
    return f"{float(x):.1f}".replace(".", ",") + "%"
def fmt_short(x):
    if abs(x) >= 1000000000:
        return f"Rp {f'{x/1000000000:.1f}'.replace('.', ',')} M"
    if abs(x) >= 1000000:
        return f"Rp {fmt_num(x/1000000)} jt"
    return fmt_rp(x)

def download_buttons(df_num, df_fmt, prefix, key_prefix):
    c1, c2 = st.columns(2)
    c1.download_button("Download CSV", df_fmt.to_csv(index=False).encode("utf-8-sig"), file_name=f"{prefix}.csv", mime="text/csv", key=f"{key_prefix}_csv", use_container_width=True)
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_num.to_excel(w, index=False)
    c2.download_button("Download Excel", out.getvalue(), file_name=f"{prefix}.xlsx", key=f"{key_prefix}_xlsx", use_container_width=True)

@st.cache_data(show_spinner="Lagi baca 30 ribu baris, sabar ya...")
def load_sheet(uploaded_bytes, sheet_name):
    df = pd.read_excel(io.BytesIO(uploaded_bytes), sheet_name=sheet_name, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    if "GM" not in df.columns:
        df["GM"] = "(Kosong)"
    if "Periode" not in df.columns:
        df["Periode"] = "(Kosong)"
    if "AM" not in df.columns:
        df["AM"] = ""
    if "Store" not in df.columns:
        df["Store"] = ""
    am_raw = df["AM"].fillna("").astype(str).str.strip()
    store_raw = df["Store"].fillna("").astype(str)
    is_am_blank = (am_raw == "") | (am_raw.str.lower() == "nan") | (am_raw == "(Kosong)")
    is_wh = store_raw.str.contains("WH AHI", case=False, na=False)
    df.loc[is_am_blank & is_wh, "AM"] = "WH WAREHOUSE"
    if "Territory" in df.columns and "City" in df.columns:
        terr_raw = df["Territory"].fillna("").astype(str).str.strip()
        city_raw = df["City"].fillna("").astype(str).str.strip()
        df["_terr_tmp"] = terr_raw
        df["_city_tmp"] = city_raw
        valid = df[(df["_terr_tmp"]!="") & (df["_terr_tmp"].str.lower()!="nan")]
        mapping_city = valid.groupby("_city_tmp")["_terr_tmp"].agg(lambda x: x.mode().iloc[0] if not x.mode().empty else x.iloc[0]).to_dict(); mapping_city.update({"KAB. JAYAPURA": "MALUKU - PAPUA"}); mapping_city.update({"KAB. JAYAPURA": "MALUKU - PAPUA"})
        is_terr_blank = (terr_raw=="") | (terr_raw.str.lower()=="nan")
        df.loc[is_terr_blank, "Territory"] = city_raw[is_terr_blank].map(mapping_city)
        df = df.drop(columns=["_terr_tmp","_city_tmp"])
    df["Periode_dt"] = pd.to_datetime(df["Periode"], format="%B %Y", errors="coerce")
    if df["Periode_dt"].isna().all():
        df["Periode_dt"] = pd.to_datetime(df["Periode"], errors="coerce")
    df["Periode"] = df["Periode_dt"].apply(lambda x: f"{MONTH_ID[x.month]} {x.year}" if pd.notna(x) else "(Kosong)")
    for c in FILTERS:
        if c in df.columns:
            df[c] = df[c].fillna("(Kosong)").astype(str).replace({"nan": "(Kosong)", "": "(Kosong)", "None": "(Kosong)"})
    for c in FILTERS:
        if c in df.columns:
            cats = df.sort_values("Periode_dt")["Periode"].unique().tolist() if c=="Periode" else sorted(df[c].unique().tolist())
            df[c] = pd.Categorical(df[c], categories=cats)
    for c in ["Value", "Qty", "SKU"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c].astype(str).str.replace(r'[^0-9.-]', '', regex=True), errors='coerce').fillna(0)
    return df

def render(df, label):
    if df is None or len(df)==0:
        st.info(f"Sheet {label} kosong. Upload Excel di sidebar kiri ya.")
        return
    latest_dt = df["Periode_dt"].max()
    latest_periode = df.loc[df["Periode_dt"]==latest_dt, "Periode"].iloc[0] if pd.notna(latest_dt) else "-"
    key_periode = f"{label}_Periode"
    if key_periode not in st.session_state:
        st.session_state[key_periode] = [str(latest_periode)]
    current = {}
    for col in FILTERS:
        k = f"{label}_{col}"
        current[col] = list(st.session_state.get(k, [])) if k in st.session_state else []
    opts_dict = {}
    for col in FILTERS:
        if col not in df.columns:
            continue
        mask = df
        for other in FILTERS:
            if other == col:
                continue
            sel_other = current.get(other, [])
            if sel_other:
                mask = mask[mask[other].isin(sel_other)]
        vals = mask[col].astype(str).unique().tolist()
        orig = df[col].cat.categories.tolist()
        opts_dict[col] = [c for c in orig if c in vals]
    for col in FILTERS:
        k = f"{label}_{col}"
        if k in st.session_state and col in opts_dict:
            cleaned = [x for x in st.session_state[k] if x in opts_dict[col]]
            if cleaned != st.session_state[k]:
                st.session_state[k] = cleaned
                current[col] = cleaned
    am_disp = ", ".join(current.get("AM", [])[:1]) if current.get("AM") else "Nasional"
    gm_disp = ", ".join(current.get("GM", [])[:1]) if current.get("GM") else "Nasional"
    store_disp = ", ".join(current.get("Store", [])[:1]) if current.get("Store") else "Nasional"
    st.markdown(f"""
    <div class="banner">
      <div><div class="banner-title">DISCONTINUE</div><div class="banner-sub">NASIONAL</div></div>
      <div class="banner-item"><div class="banner-label">📅 PERIODE</div><div class="banner-value">{latest_periode}</div></div>
      <div class="banner-item"><div class="banner-label">👤 AM</div><div class="banner-value">{am_disp}</div></div>
      <div class="banner-item"><div class="banner-label">🏪 STORE</div><div class="banner-value">{store_disp}</div></div>
      <div class="banner-item"><div class="banner-label">👥 GM</div><div class="banner-value">{gm_disp}</div></div>
    </div>
    <div class="status-row"><div><span class="dot">●</span> Terhubung &nbsp;•&nbsp; {label} &nbsp;•&nbsp; Periode terakhir {latest_periode}</div><div>Auto update</div></div>
    """, unsafe_allow_html=True)
    if st.button("↻ Refresh", use_container_width=False):
        st.rerun()
    st.markdown('<div class="section-header">FILTER</div><div class="section-body">', unsafe_allow_html=True)
    selected = {}
    cols = st.columns(3)
    for i, col in enumerate([c for c in FILTERS if c in df.columns]):
        sel = cols[i%3].multiselect(col, opts_dict.get(col, []), key=f"{label}_{col}")
        selected[col] = sel
    st.markdown('</div>', unsafe_allow_html=True)
    filtered = df
    for col, sel in selected.items():
        if sel:
            filtered = filtered[filtered[col].isin(sel)]
    filtered_trend = df
    for col, sel in selected.items():
        if sel and col != "Periode":
            filtered_trend = filtered_trend[filtered_trend[col].isin(sel)]
    total_value = int(filtered["Value"].sum()) if len(filtered)>0 else 0
    total_qty = int(filtered["Qty"].sum()) if len(filtered)>0 else 0
    total_sku = int(filtered["SKU"].sum()) if len(filtered)>0 else 0
    st.markdown('<div class="section-header">OVERVIEW NASIONAL</div><div class="section-body">', unsafe_allow_html=True)
    c1,c2,c3 = st.columns(3)
    c1.markdown(f'<div class="kpi-teal"><div class="kpi-label2">💾 &nbsp; STOCK VALUE</div><div class="kpi-value2">{fmt_rp(total_value)}</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="kpi-red"><div class="kpi-label2">📦 &nbsp; QTY</div><div class="kpi-value2">{fmt_num(total_qty)}</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="kpi-purple"><div class="kpi-label2">▦ &nbsp; COUNT SKU</div><div class="kpi-value2">{fmt_num(total_sku)}</div></div>', unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-header">TREN VALUE PER PERIODE</div><div class="section-body">', unsafe_allow_html=True)
    trend = filtered_trend.groupby(["Periode_dt","Periode"], observed=True)["Value"].sum().reset_index().sort_values("Periode_dt")
    if len(trend) > 0:
        trend["% Penurunan Value"] = ((trend["Value"] - trend["Value"].shift(1)) / trend["Value"].shift(1) * 100)
        fig = go.Figure()
        fig.add_trace(go.Bar(x=trend["Periode"], y=trend["Value"], name="Value", marker_color="#E30613", text=trend["Value"].apply(fmt_short), textposition="outside", hovertemplate="%{x}<br>Value: %{y:,.0f}<extra></extra>"))
        fig.add_trace(go.Scatter(x=trend["Periode"], y=trend["% Penurunan Value"], name="% Penurunan Value", yaxis="y2", mode="lines+markers+text", text=trend["% Penurunan Value"].apply(lambda x: "-" if pd.isna(x) else fmt_pct(x)), textposition="bottom center", line=dict(color="#1A1A1A", width=3), marker=dict(color="white", line=dict(color="#1A1A1A", width=2), size=8), hovertemplate="%{x}<br>Penurunan: %{y:.1f}%<extra></extra>"))
        fig.update_layout(title=f"Combo: Value (batang) + % Penurunan Value (garis) {trend['Periode'].iloc[0]} sampai {trend['Periode'].iloc[-1]}", xaxis_title="Periode", yaxis=dict(title="Value", tickprefix="Rp ", gridcolor="#EEEEEE"), yaxis2=dict(title="% Penurunan Value", overlaying="y", side="right", ticksuffix="%", gridcolor="rgba(0,0,0,0)"), barmode="group", plot_bgcolor="white", paper_bgcolor="white", margin=dict(l=20, r=20, t=60, b=20), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0))
        st.plotly_chart(fig, use_container_width=True)
        trend["Selisih"] = trend["Value"].diff()
        trend_fmt = trend.copy()
        trend_fmt["Value"] = trend_fmt["Value"].apply(fmt_rp)
        trend_fmt["Selisih"] = trend_fmt["Selisih"].apply(lambda x: "-" if pd.isna(x) else fmt_rp(x))
        trend_fmt["% Penurunan Value"] = trend_fmt["% Penurunan Value"].apply(fmt_pct)
        st.dataframe(trend_fmt[["Periode","Value","Selisih","% Penurunan Value"]], use_container_width=True, hide_index=True)
        download_buttons(trend[["Periode","Value","Selisih","% Penurunan Value"]], trend_fmt[["Periode","Value","Selisih","% Penurunan Value"]], f"tren_{label.lower()}", f"tren_{label}")
        if len(trend) >= 2:
            first_v = trend["Value"].iloc[0]
            last_v = trend["Value"].iloc[-1]
            pct_total = ((last_v - first_v) / first_v * 100) if first_v else 0
            st.markdown(f'<div class="penurunan-card">% Penurunan Value dari <b>{trend["Periode"].iloc[0]}</b> ke <b>{trend["Periode"].iloc[-1]}</b>: <b>{fmt_pct(pct_total)}</b> &nbsp;|&nbsp; Selisih: <b>{fmt_rp(last_v-first_v)}</b></div>', unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)
    active = [f"{k}: {', '.join(v)}" for k,v in selected.items() if v and k!="Periode"]
    active_str = " | ".join(active) if active else "Nasional"
    group_by = st.selectbox(f"Grouping {label}", ["Nasional (Total)"] + [c for c in FILTERS if c in df.columns and c!="Periode"], key=f"g_{label}")
    st.markdown(f'<div class="section-header">SUMMARY PER {group_by.upper()} - {active_str}</div><div class="section-body">', unsafe_allow_html=True)
    if group_by == "Nasional (Total)":
        result = pd.DataFrame([{"Kategori":"NASIONAL","Value":total_value,"Qty":total_qty,"SKU":total_sku}])
        pct_all = ((trend["Value"].iloc[-1]-trend["Value"].iloc[0])/trend["Value"].iloc[0]*100) if len(trend)>=2 and trend["Value"].iloc[0] else 0
        result["% Penurunan Value"] = [pct_all]
    else:
        result = filtered.groupby(group_by, observed=True)[["Value","Qty","SKU"]].sum().reset_index()
        result = result.rename(columns={group_by:"Kategori"}).sort_values("Value", ascending=False)
        min_dt = filtered_trend["Periode_dt"].min()
        max_dt = filtered_trend["Periode_dt"].max()
        if pd.notna(min_dt) and pd.notna(max_dt) and min_dt != max_dt:
            early = filtered_trend[filtered_trend["Periode_dt"]==min_dt].groupby(group_by, observed=True)["Value"].sum()
            late = filtered_trend[filtered_trend["Periode_dt"]==max_dt].groupby(group_by, observed=True)["Value"].sum()
            pct_map = ((late - early) / early * 100).replace([float("inf"), float("-inf")], 0).fillna(0)
            result["% Penurunan Value"] = result["Kategori"].map(pct_map).fillna(0)
            early_total = filtered_trend[filtered_trend["Periode_dt"]==min_dt]["Value"].sum()
            late_total = filtered_trend[filtered_trend["Periode_dt"]==max_dt]["Value"].sum()
            pct_grand = ((late_total - early_total) / early_total * 100) if early_total else 0
        else:
            result["% Penurunan Value"] = 0
            pct_grand = 0
        grand = {"Kategori":"GRAND TOTAL", "Value": int(result["Value"].sum()), "Qty": int(result["Qty"].sum()), "SKU": int(result["SKU"].sum()), "% Penurunan Value": pct_grand}
        result = pd.concat([result, pd.DataFrame([grand])], ignore_index=True)
    result_fmt = result.copy()
    result_fmt["Value"] = result_fmt["Value"].apply(fmt_rp)
    result_fmt["Qty"] = result_fmt["Qty"].apply(fmt_num)
    result_fmt["SKU"] = result_fmt["SKU"].apply(fmt_num)
    result_fmt["% Penurunan Value"] = result_fmt["% Penurunan Value"].apply(fmt_pct)
    pct_col = list(result_fmt.columns).index("% Penurunan Value")
    _result_no_grand = result[result["Kategori"] != "GRAND TOTAL"]
    top3_idx = _result_no_grand["% Penurunan Value"].nlargest(3).index.tolist()
    def style_grand(row):
                if row["Kategori"] == "GRAND TOTAL":
                    return ["background-color: #E30613; color: white; font-weight: 800; border-top: 3px solid #1A1A1A;"] * len(row)
                styles = [""] * len(row)
                if row.name in top3_idx:
                        styles[pct_col] = "color: red; font-weight: bold"
                else:
                        styles[pct_col] = "font-weight: bold"
                return styles
    st.dataframe(result_fmt.style.apply(style_grand, axis=1), use_container_width=True, hide_index=True)
    download_buttons(result, result_fmt, f"summary_{label.lower()}_{group_by.lower().replace(' ', '_')}", f"summary_{label}_{group_by}")
    if len(result) > 1:
        pie_data = result[result["Kategori"]!="GRAND TOTAL"].copy()
        if group_by == "Batch":
            palette = ["#E30613", "#0E9A8B", "#8E24C9", "#FF7A00", "#1A1A1A", "#2E7DFF", "#FFC107", "#00B67A", "#FF4081", "#607D8B"]
            fig_pie = go.Figure(data=[go.Pie(labels=pie_data["Kategori"], values=pie_data["Value"], hole=0.58, marker=dict(colors=palette[:len(pie_data)], line=dict(color="white", width=2)), textinfo="label+percent", texttemplate="%{label}<br>%{percent:.1%}", hovertemplate="%{label}<br>Value: %{value:,.0f}<extra></extra>", sort=False)])
            fig_pie.update_layout(title="Summary per Batch (Donut)", annotations=[dict(text=f"Total<br>{fmt_rp(pie_data['Value'].sum())}", x=0.5, y=0.5, font_size=15, showarrow=False)], plot_bgcolor="white", paper_bgcolor="white", margin=dict(l=20, r=20, t=60, b=20), height=460)
            st.plotly_chart(fig_pie, use_container_width=True)
        elif group_by == "Territory":
            def get_coord(name):
                u = str(name).upper()
                mapping = [("JABODETABEK", (-6.2,106.8)), ("JAKARTA", (-6.2,106.8)), ("BANTEN", (-6.4,106.1)), ("JAWA BARAT", (-6.9,107.6)), ("JAWA TENGAH", (-7.0,110.4)), ("JAWA TIMUR", (-7.3,112.7)), ("SUMATERA UTARA", (3.6,98.7)), ("SUMUT", (3.6,98.7)), ("BATAM", (1.13,104.03)), ("MEDAN", (3.6,98.7)), ("SUMATERA BARAT", (-0.9,100.4)), ("SUMBAR", (-0.9,100.4)), ("SUMATERA SELATAN", (-3.0,104.8)), ("SUMSEL", (-3.0,104.8)), ("LAMPUNG", (-5.4,105.3)), ("RIAU", (0.5,101.4)), ("KALIMANTAN BARAT", (0.0,109.3)), ("KALBAR", (0.0,109.3)), ("KALIMANTAN TENGAH", (-2.2,113.9)), ("KALTENG", (-2.2,113.9)), ("KALIMANTAN SELATAN", (-3.3,114.6)), ("KALSEL", (-3.3,114.6)), ("KALIMANTAN TIMUR", (0.5,117.1)), ("KALTIM", (0.5,117.1)), ("KALIMANTAN UTARA", (3.0,117.5)), ("KALTARA", (3.0,117.5)), ("SULAWESI UTARA", (1.5,124.8)), ("SULUT", (1.5,124.8)), ("SULAWESI SELATAN", (-5.1,119.4)), ("SULSEL", (-5.1,119.4)), ("SULAWESI TENGAH", (-1.2,120.4)), ("SULTENG", (-1.2,120.4)), ("BALI", (-8.4,115.2)), ("NUSA TENGGARA BARAT", (-8.6,116.1)), ("NTB", (-8.6,116.1)), ("NUSA TENGGARA TIMUR", (-10.2,123.5)), ("NTT", (-10.2,123.5)), ("MALUKU", (-3.2,128.2)), ("PAPUA BARAT", (-1.8,133.0)), ("PAPUA", (-3.5,136.0)), ("SUMATERA", (0.5,102.0)), ("KALIMANTAN", (0.5,114.0)), ("SULAWESI", (-2.0,121.0)), ("JAWA", (-7.5,110.0))]
                for kw, coord in mapping:
                    if kw in u:
                        return coord
                return None
            mapped = []
            unknown = []
            for _, r in pie_data.iterrows():
                c = get_coord(r["Kategori"])
                if c:
                    mapped.append((r, c))
                else:
                    unknown.append(str(r["Kategori"]))
            if unknown:
                st.warning(f"Territory ini belum ada titiknya: {', '.join(unknown)}. Kirim listnya ke Meta ya.")
            if mapped:
                lats = [c[0] for _, c in mapped]
                lons = [c[1] for _, c in mapped]
                vals = [float(r["Value"]) for r, _ in mapped]
                maxv = max(vals) if vals else 1
                sizes = [12 + 38 * ((v/maxv)**0.5 if maxv else 0) for v in vals]
                hover = [f"{r['Kategori']}<br>Value: {fmt_rp(r['Value'])}<br>Qty: {fmt_num(r['Qty'])}<br>SKU: {fmt_num(r['SKU'])}<br>% Penurunan Value: {fmt_pct(r['% Penurunan Value'])}" for r, _ in mapped]
                fig_map = go.Figure(go.Scattergeo(lon=lons, lat=lats, mode="markers+text", text=[str(r["Kategori"]) for r, _ in mapped], textposition="top center", textfont=dict(size=10, color="white"), hovertext=hover, hoverinfo="text", marker=dict(size=sizes, sizemode="area", sizemin=8, color="white", line=dict(color="#7A0000", width=2))))
                fig_map.update_layout(title="Peta Indonesia per Territory - Besar titik sesuai Value", height=750, geo=dict(scope="asia", center=dict(lat=-2.5, lon=118), projection_scale=3.6, showland=True, landcolor="#E30613", subunitcolor="white", countrycolor="white", showcountries=True, coastlinecolor="white", showocean=True, oceancolor="white", bgcolor="white"))
                st.plotly_chart(fig_map, use_container_width=True)
            else:
                st.info("Belum ada Territory yang cocok sama titik peta.")
        else:
            top = pie_data.head(15).iloc[::-1]
            fig2 = go.Figure(go.Bar(x=top["Value"], y=top["Kategori"], orientation="h", marker_color="#E30613", text=top["Value"].apply(fmt_short), textposition="outside", hovertemplate="%{y}<br>Value: %{x:,.0f}<extra></extra>"))
            fig2.update_layout(title=f"Top Value per {group_by}", xaxis=dict(tickprefix="Rp ", gridcolor="#EEEEEE"), yaxis=dict(gridcolor="#EEEEEE"), plot_bgcolor="white", paper_bgcolor="white", margin=dict(l=20, r=20, t=50, b=20), height=420)
            st.plotly_chart(fig2, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

st.sidebar.header("Upload Sumber Data")
uploaded = None #("Upload Excel (Inventory & Sales)", type=["xlsx"])
df_inv = df_sales = None
b = None
if uploaded:
    b = uploaded.getvalue()
else:
    try:
        with open("data.xlsx", "rb") as f:
            b = f.read()
        st.sidebar.success("Memakai data.xlsx otomatis")
    except FileNotFoundError:
        b = None
if b is not None:
    xls = pd.ExcelFile(io.BytesIO(b))
    st.sidebar.success(f"Sheet: {', '.join(xls.sheet_names)}")
    for s in xls.sheet_names:
        if "inventory" in s.lower():
            df_inv = load_sheet(b, s)
        if "sales" in s.lower():
            df_sales = load_sheet(b, s)
else:
    st.info("Upload file Excel di sidebar kiri ya.")
t1,t2 = st.tabs(["INVENTORY","SALES"])
with t1: render(df_inv, "Inventory")
with t2: render(df_sales, "Sales")