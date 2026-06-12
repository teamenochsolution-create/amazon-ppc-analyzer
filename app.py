import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO

st.set_page_config(page_title="Amazon PPC Analyzer", page_icon="📊", layout="wide")

# ── CSS ──
st.markdown("""
<style>
.metric-card {
    background: #f8f9fa; border-radius: 10px; padding: 15px; text-align: center;
    border-left: 4px solid #3498db;
}
.metric-bad { border-left-color: #e74c3c; background: #fdedec; }
.metric-good { border-left-color: #27ae60; background: #eafaf1; }
.metric-warn { border-left-color: #f39c12; background: #fef9e7; }
.big-number { font-size: 28px; font-weight: bold; margin: 5px 0; }
.metric-label { font-size: 12px; color: #7f8c8d; }
</style>
""", unsafe_allow_html=True)

def metric_card(label, value, status="neutral"):
    css_class = {"bad": "metric-bad", "good": "metric-good", "warn": "metric-warn"}.get(status, "metric-card")
    return f'<div class="metric-card {css_class}"><div class="metric-label">{label}</div><div class="big-number">{value}</div></div>'


# ═══════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════
with st.sidebar:
    st.title("📊 Amazon PPC Analyzer")
    st.markdown("---")
    target_acos = st.slider("Target ACOS (%)", 10, 80, 40, 5) / 100
    neg_spend_threshold = st.slider("Neg KW: Min spend ($)", 1, 20, 5)
    neg_click_threshold = st.slider("Neg KW: Min clicks (for low spend)", 1, 10, 3)

    st.markdown("---")
    st.markdown("### Upload Reports")
    st.caption("Amazon Seller Central에서 다운받은 리포트를 업로드하세요.")

    search_term_file = st.file_uploader("Search Term Report", type=["csv", "xlsx"], key="st")
    target_file = st.file_uploader("Target Report", type=["csv", "xlsx"], key="tgt")
    campaign_file = st.file_uploader("Campaign Report (optional)", type=["csv", "xlsx"], key="camp")
    placement_file = st.file_uploader("Placement Report (optional)", type=["csv", "xlsx"], key="place")
    product_file = st.file_uploader("Advertised Product Report (optional)", type=["csv", "xlsx"], key="prod")
    bulk_file = st.file_uploader("Bulk Sheet (optional)", type=["csv", "xlsx"], key="bulk")


# ═══════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════
def load_file(f):
    if f is None: return None
    try:
        if f.name.endswith('.csv'):
            return pd.read_csv(f, encoding='utf-8-sig')
        else:
            return pd.read_excel(f)
    except:
        try:
            f.seek(0)
            return pd.read_csv(f, encoding='cp949')
        except:
            return None

def safe_div(a, b):
    return a / b if b and b > 0 else 0

def acos_color(val, target):
    if val is None or pd.isna(val): return "⚪"
    if val <= target * 0.7: return "🟢"
    if val <= target: return "🟡"
    if val <= target * 2: return "🟠"
    return "🔴"

def to_excel(dataframes_dict):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for name, df in dataframes_dict.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    return output.getvalue()


# ═══════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════
if not search_term_file and not target_file:
    st.title("📊 Amazon PPC Analyzer")
    st.markdown("### 사용법")
    st.markdown("""
    1. **왼쪽 사이드바**에서 리포트 파일 업로드
    2. **Search Term Report** 또는 **Target Report** 중 최소 1개 필요
    3. 업로드하면 자동으로 분석 시작
    4. 분석 결과를 엑셀로 다운로드 가능

    **지원 리포트:**
    | 리포트 | 필수 | 설명 |
    |---|---|---|
    | Search Term Report | ✅ 권장 | 검색어별 성과 → 네거티브 추천 |
    | Target Report | ✅ 권장 | 타겟별 입찰가 → 비딩 최적화 |
    | Campaign Report | 선택 | 캠페인 레벨 성과 |
    | Placement Report | 선택 | 배치별 성과 (TOS/PP) |
    | Advertised Product Report | 선택 | ASIN별 광고 성과 |
    | Bulk Sheet | 선택 | 전체 캠페인 구조 |
    """)
    st.stop()


# ═══════════════════════════════════════════════════
# LOAD DATA
# ═══════════════════════════════════════════════════
st.title("📊 Amazon PPC Analysis")

df_st = load_file(search_term_file)
df_tgt = load_file(target_file)
df_camp = load_file(campaign_file)
df_place = load_file(placement_file)
df_prod = load_file(product_file)
df_bulk = load_file(bulk_file)

export_sheets = {}

# ═══════════════════════════════════════════════════
# TAB STRUCTURE
# ═══════════════════════════════════════════════════
tabs = st.tabs(["📈 Overview", "🚫 Negative Keywords", "💰 Bid Optimization",
                "🏗️ Structure", "⚡ Quick Wins",
                "📍 Placements", "📦 Products", "📋 Bulk Structure"])


# ═══════════════════════════════════════════════════
# TAB 1: OVERVIEW
# ═══════════════════════════════════════════════════
with tabs[0]:
    if df_st is not None:
        # Normalize column names
        col_map = {}
        for col in df_st.columns:
            cl = col.strip().lower()
            if 'campaign' in cl and 'name' in cl: col_map['campaign'] = col
            elif 'ad group' in cl and 'name' in cl: col_map['adgroup'] = col
            elif 'search term' in cl or 'customer search' in cl: col_map['search_term'] = col
            elif 'targeting' in cl and 'match' not in cl: col_map['targeting'] = col
            elif 'match' in cl and 'type' in cl: col_map['match_type'] = col
            elif cl == 'spend' or 'cost' in cl and 'acos' not in cl and 'cpc' not in cl:
                if 'spend' not in col_map: col_map['spend'] = col
            elif '7 day total sales' in cl or (cl == 'sales' and 'acos' not in cl):
                if 'sales' not in col_map: col_map['sales'] = col
            elif '7 day total orders' in cl or cl == 'orders':
                if 'orders' not in col_map: col_map['orders'] = col
            elif 'impression' in cl and 'share' not in cl:
                if 'impressions' not in col_map: col_map['impressions'] = col
            elif cl == 'clicks' or cl == 'click':
                if 'clicks' not in col_map: col_map['clicks'] = col
            elif 'click-thru' in cl or cl == 'ctr':
                if 'ctr' not in col_map: col_map['ctr'] = col
            elif 'cpc' in cl or 'cost per click' in cl:
                if 'cpc' not in col_map: col_map['cpc'] = col

        df = df_st.copy()
        for key, orig_col in col_map.items():
            if key not in ['campaign', 'adgroup', 'search_term', 'targeting', 'match_type']:
                df[orig_col] = pd.to_numeric(df[orig_col], errors='coerce').fillna(0)

        spend_col = col_map.get('spend', 'Spend')
        sales_col = col_map.get('sales', '7 Day Total Sales ')
        orders_col = col_map.get('orders', '7 Day Total Orders (#)')
        imp_col = col_map.get('impressions', 'Impressions')
        click_col = col_map.get('clicks', 'Clicks')
        camp_col = col_map.get('campaign', 'Campaign Name')
        ag_col = col_map.get('adgroup', 'Ad Group Name')
        st_col = col_map.get('search_term', 'Customer Search Term')
        match_col = col_map.get('match_type', 'Match Type')

        total_spend = df[spend_col].sum()
        total_sales = df[sales_col].sum()
        total_orders = df[orders_col].sum()
        total_clicks = df[click_col].sum()
        total_imps = df[imp_col].sum()
        overall_acos = safe_div(total_spend, total_sales)
        overall_roas = safe_div(total_sales, total_spend)
        overall_ctr = safe_div(total_clicks, total_imps)
        overall_cvr = safe_div(total_orders, total_clicks)

        # Metrics row
        cols = st.columns(5)
        with cols[0]:
            st.markdown(metric_card("Total Spend", f"${total_spend:,.2f}"), unsafe_allow_html=True)
        with cols[1]:
            st.markdown(metric_card("Total Sales", f"${total_sales:,.2f}"), unsafe_allow_html=True)
        with cols[2]:
            status = "good" if overall_acos <= target_acos else "bad"
            st.markdown(metric_card("ACOS", f"{overall_acos*100:.1f}%", status), unsafe_allow_html=True)
        with cols[3]:
            st.markdown(metric_card("ROAS", f"{overall_roas:.2f}x"), unsafe_allow_html=True)
        with cols[4]:
            st.markdown(metric_card("Orders", f"{total_orders:,.0f}"), unsafe_allow_html=True)

        cols2 = st.columns(4)
        with cols2[0]:
            st.markdown(metric_card("Target ACOS", f"{target_acos*100:.0f}%", "good"), unsafe_allow_html=True)
        with cols2[1]:
            gap = (overall_acos - target_acos) * 100
            st.markdown(metric_card("ACOS Gap", f"{gap:+.1f}%p", "bad" if gap > 0 else "good"), unsafe_allow_html=True)
        with cols2[2]:
            st.markdown(metric_card("CTR", f"{overall_ctr*100:.2f}%"), unsafe_allow_html=True)
        with cols2[3]:
            st.markdown(metric_card("CVR", f"{overall_cvr*100:.2f}%"), unsafe_allow_html=True)

        st.markdown("---")

        # Campaign performance table
        st.subheader("Campaign Performance")
        camp_perf = df.groupby(camp_col).agg({
            spend_col: 'sum', sales_col: 'sum', orders_col: 'sum',
            click_col: 'sum', imp_col: 'sum'
        }).reset_index()
        camp_perf['ACOS'] = camp_perf.apply(lambda r: safe_div(r[spend_col], r[sales_col]), axis=1)
        camp_perf['ROAS'] = camp_perf.apply(lambda r: safe_div(r[sales_col], r[spend_col]), axis=1)
        camp_perf['CTR'] = camp_perf.apply(lambda r: safe_div(r[click_col], r[imp_col]), axis=1)
        camp_perf['CVR'] = camp_perf.apply(lambda r: safe_div(r[orders_col], r[click_col]), axis=1)
        camp_perf['Flag'] = camp_perf.apply(lambda r:
            "🔴 PAUSE" if r[sales_col] == 0 and r[spend_col] > 10 else
            "🔴 CRITICAL" if r['ACOS'] > target_acos * 2 and r[spend_col] > 10 else
            "🟠 HIGH ACOS" if r['ACOS'] > target_acos and r[spend_col] > 5 else
            "🟢 PROFITABLE" if r['ACOS'] > 0 and r['ACOS'] <= target_acos else
            "⚪ LOW DATA", axis=1)
        camp_perf = camp_perf.sort_values(spend_col, ascending=False)

        # Format for display
        display_camp = camp_perf.copy()
        display_camp[spend_col] = display_camp[spend_col].apply(lambda x: f"${x:,.2f}")
        display_camp[sales_col] = display_camp[sales_col].apply(lambda x: f"${x:,.2f}")
        display_camp['ACOS'] = display_camp['ACOS'].apply(lambda x: f"{x*100:.1f}%" if x > 0 else "N/A")
        display_camp['ROAS'] = display_camp['ROAS'].apply(lambda x: f"{x:.2f}")
        display_camp['CTR'] = display_camp['CTR'].apply(lambda x: f"{x*100:.2f}%")
        display_camp['CVR'] = display_camp['CVR'].apply(lambda x: f"{x*100:.1f}%")

        st.dataframe(display_camp, use_container_width=True, height=400)
        export_sheets['Campaign Performance'] = camp_perf

        # Charts
        col_a, col_b = st.columns(2)
        with col_a:
            top10 = camp_perf.head(10).copy()
            fig = go.Figure()
            fig.add_trace(go.Bar(name='Spend', x=top10[camp_col], y=top10[spend_col], marker_color='#e74c3c'))
            fig.add_trace(go.Bar(name='Sales', x=top10[camp_col], y=top10[sales_col], marker_color='#27ae60'))
            fig.update_layout(title="Top 10 Campaigns: Spend vs Sales", barmode='group', height=400,
                             xaxis_tickangle=-45, margin=dict(b=120))
            st.plotly_chart(fig, use_container_width=True)

        with col_b:
            camp_with_spend = camp_perf[camp_perf[spend_col] > 0].copy()
            fig2 = px.scatter(camp_with_spend, x=spend_col, y=sales_col,
                             size=orders_col, color='Flag',
                             hover_name=camp_col,
                             title="Spend vs Sales (bubble = orders)",
                             color_discrete_map={
                                 "🟢 PROFITABLE": "#27ae60",
                                 "🟠 HIGH ACOS": "#f39c12",
                                 "🔴 CRITICAL": "#e74c3c",
                                 "🔴 PAUSE": "#c0392b",
                                 "⚪ LOW DATA": "#bdc3c7"
                             })
            fig2.update_layout(height=400)
            st.plotly_chart(fig2, use_container_width=True)

    else:
        st.warning("Search Term Report를 업로드하세요.")


# ═══════════════════════════════════════════════════
# TAB 2: NEGATIVE KEYWORDS
# ═══════════════════════════════════════════════════
with tabs[1]:
    if df_st is not None:
        st.subheader("🚫 Negative Keyword Recommendations")

        neg_list = []
        for _, row in df.iterrows():
            spend = row[spend_col]
            sales = row[sales_col]
            clicks = row[click_col]
            acos = safe_div(spend, sales)
            st_name = row.get(st_col, '')
            campaign = row.get(camp_col, '')
            adgroup = row.get(ag_col, '')

            reason = None; action = None; priority = None

            if spend >= neg_spend_threshold and sales == 0:
                reason = f"Spend ${spend:.2f}, 0 sales"
                action = "Negative Exact"
                priority = "🔴 HIGH"
            elif spend >= neg_spend_threshold * 0.6 and sales == 0 and clicks >= neg_click_threshold:
                reason = f"Spend ${spend:.2f}, {int(clicks)} clicks, 0 sales"
                action = "Negative Exact"
                priority = "🟠 MEDIUM"
            elif acos > target_acos * 2 and spend >= 10:
                reason = f"ACOS {acos*100:.0f}% (>{target_acos*200:.0f}%)"
                action = "Negative Exact"
                priority = "🔴 HIGH"
            elif acos > target_acos and spend >= 15 and row.get(orders_col, 0) <= 1:
                reason = f"ACOS {acos*100:.0f}%, low orders"
                action = "Review / Bid Down"
                priority = "🟡 LOW"

            if reason:
                neg_list.append({
                    'Priority': priority,
                    'Campaign': campaign,
                    'Ad Group': adgroup,
                    'Search Term': st_name,
                    'Spend': spend,
                    'Sales': sales,
                    'Clicks': int(clicks),
                    'ACOS': f"{acos*100:.0f}%" if sales > 0 else "N/A",
                    'Action': action,
                    'Reason': reason,
                })

        df_neg = pd.DataFrame(neg_list)
        if len(df_neg) > 0 and 'Spend' in df_neg.columns:
            df_neg = df_neg.sort_values('Spend', ascending=False)

        if len(df_neg) > 0:
            # Summary metrics
            cols = st.columns(4)
            high_negs = df_neg[df_neg['Priority'] == '🔴 HIGH']
            med_negs = df_neg[df_neg['Priority'] == '🟠 MEDIUM']
            total_saveable = df_neg[df_neg['Action'] == 'Negative Exact']['Spend'].sum()

            with cols[0]:
                st.markdown(metric_card("Total Candidates", f"{len(df_neg)}"), unsafe_allow_html=True)
            with cols[1]:
                st.markdown(metric_card("HIGH Priority", f"{len(high_negs)}", "bad"), unsafe_allow_html=True)
            with cols[2]:
                st.markdown(metric_card("Est. Saveable", f"${total_saveable:,.2f}", "good"), unsafe_allow_html=True)
            with cols[3]:
                new_acos = safe_div(total_spend - total_saveable, total_sales) * 100
                st.markdown(metric_card("Projected ACOS", f"{new_acos:.1f}%", "good" if new_acos <= target_acos*100 else "warn"), unsafe_allow_html=True)

            # Filter
            priority_filter = st.multiselect("Filter by priority", df_neg['Priority'].unique().tolist(),
                                             default=df_neg['Priority'].unique().tolist())
            filtered = df_neg[df_neg['Priority'].isin(priority_filter)]

            st.dataframe(filtered, use_container_width=True, height=500)
            export_sheets['Negative Keywords'] = df_neg
        else:
            st.success("No negative keyword candidates found with current thresholds.")
    else:
        st.warning("Search Term Report를 업로드하세요.")


# ═══════════════════════════════════════════════════
# TAB 3: BID OPTIMIZATION
# ═══════════════════════════════════════════════════
with tabs[2]:
    if df_tgt is not None:
        st.subheader("💰 Bid Optimization Recommendations")

        # Normalize target report columns
        tgt = df_tgt.copy()
        for col in tgt.columns:
            cl = col.strip().lower()
            if 'bid' in cl and 'suggest' not in cl and 'usd' in cl:
                tgt.rename(columns={col: 'Bid'}, inplace=True)
            elif 'suggested' in cl and 'median' in cl:
                tgt.rename(columns={col: 'Suggested Bid'}, inplace=True)
            elif 'suggested' in cl and 'low' in cl:
                tgt.rename(columns={col: 'Bid Low'}, inplace=True)
            elif 'suggested' in cl and 'high' in cl:
                tgt.rename(columns={col: 'Bid High'}, inplace=True)

        for col in ['Bid', 'Suggested Bid', 'Bid Low', 'Bid High', 'Impressions', 'Clicks',
                     'Total cost (USD)', 'Sales (USD)', 'Purchases', 'ACOS', 'ROAS']:
            if col in tgt.columns:
                tgt[col] = pd.to_numeric(tgt[col], errors='coerce').fillna(0)

        bid_recs = []
        kw_col = 'Keyword' if 'Keyword' in tgt.columns else tgt.columns[1]
        match_col_t = 'Target match type' if 'Target match type' in tgt.columns else 'Match Type'
        state_col = [c for c in tgt.columns if 'state' in c.lower() or c == 'State']
        state_col = state_col[0] if state_col else None

        for _, row in tgt.iterrows():
            if state_col and str(row.get(state_col, '')).upper() != 'ENABLED': continue

            bid = row.get('Bid', 0)
            bid_med = row.get('Suggested Bid', 0)
            bid_high = row.get('Bid High', 0)
            spend = row.get('Total cost (USD)', 0)
            sales = row.get('Sales (USD)', 0)
            acos = row.get('ACOS', 0)
            impressions = row.get('Impressions', 0)

            recs = []
            priority = "⚪"

            if acos > 0 and acos < target_acos and sales > 0:
                new_bid = min(bid * 1.2, bid_high) if bid_high > 0 else bid * 1.2
                recs.append(f"✅ Profitable (ACOS {acos*100:.0f}%). Bid up → ${new_bid:.2f}")
                priority = "🟢 SCALE"

            if acos > target_acos and spend > 5:
                ratio = target_acos / acos if acos > 0 else 0.5
                new_bid = max(bid * ratio, 0.30)
                recs.append(f"⬇️ High ACOS ({acos*100:.0f}%). Bid down → ${new_bid:.2f}")
                priority = "🟠 BID DOWN"

            if spend > 10 and sales == 0:
                recs.append(f"🛑 ${spend:.2f} spent, 0 sales. Pause or bid $0.30")
                priority = "🔴 PAUSE"

            if bid_med > 0 and bid < bid_med * 0.5 and impressions < 50 and impressions > 0:
                recs.append(f"📉 Low impressions. Bid ${bid:.2f} << suggested ${bid_med:.2f}")
                if priority == "⚪": priority = "🟡 REVIEW"

            if recs:
                bid_recs.append({
                    'Priority': priority,
                    'Keyword': row.get(kw_col, ''),
                    'Match Type': row.get(match_col_t, ''),
                    'Current Bid': f"${bid:.2f}",
                    'Suggested Bid': f"${bid_med:.2f}" if bid_med > 0 else "N/A",
                    'Spend': spend,
                    'Sales': sales,
                    'ACOS': f"{acos*100:.0f}%" if acos > 0 else "N/A",
                    'Recommendation': " | ".join(recs),
                })

        df_bid = pd.DataFrame(bid_recs)
        if len(df_bid) > 0 and 'Spend' in df_bid.columns:
            df_bid = df_bid.sort_values('Spend', ascending=False)
        if len(df_bid) > 0:
            cols = st.columns(3)
            scale_count = len(df_bid[df_bid['Priority'] == '🟢 SCALE'])
            down_count = len(df_bid[df_bid['Priority'] == '🟠 BID DOWN'])
            pause_count = len(df_bid[df_bid['Priority'] == '🔴 PAUSE'])
            with cols[0]: st.markdown(metric_card("Scale Up", f"{scale_count}", "good"), unsafe_allow_html=True)
            with cols[1]: st.markdown(metric_card("Bid Down", f"{down_count}", "warn"), unsafe_allow_html=True)
            with cols[2]: st.markdown(metric_card("Pause", f"{pause_count}", "bad"), unsafe_allow_html=True)

            st.dataframe(df_bid, use_container_width=True, height=500)
            export_sheets['Bid Optimization'] = df_bid
        else:
            st.info("No bid recommendations with current data.")
    else:
        st.info("Target Report를 업로드하면 입찰가 최적화 분석이 나옵니다.")


# ═══════════════════════════════════════════════════
# TAB 4: STRUCTURE
# ═══════════════════════════════════════════════════
with tabs[3]:
    if df_st is not None:
        st.subheader("🏗️ Campaign Structure Recommendations")

        structure_recs = []
        for camp_name, group in df.groupby(camp_col):
            camp_spend = group[spend_col].sum()
            camp_sales = group[sales_col].sum()
            camp_orders = group[orders_col].sum()
            camp_acos = safe_div(camp_spend, camp_sales)
            name_lower = str(camp_name).lower()

            # Auto campaign checks
            if 'auto' in name_lower and camp_spend > 50:
                converting_terms = group[group[sales_col] > 0]
                if len(converting_terms) > 0:
                    structure_recs.append({
                        'Campaign': camp_name, 'Spend': camp_spend, 'Sales': camp_sales,
                        'ACOS': f"{camp_acos*100:.0f}%" if camp_acos > 0 else "N/A",
                        'Issue': "Auto campaign with converting terms",
                        'Recommendation': f"Harvest {len(converting_terms)} converting search terms → Manual Exact. Negative in Auto.",
                        'Priority': '🟠'
                    })

            # High ACOS
            if camp_acos > target_acos * 2 and camp_spend > 50:
                structure_recs.append({
                    'Campaign': camp_name, 'Spend': camp_spend, 'Sales': camp_sales,
                    'ACOS': f"{camp_acos*100:.0f}%",
                    'Issue': f"ACOS {camp_acos*100:.0f}% (>{target_acos*200:.0f}%)",
                    'Recommendation': "Pause non-converters. Keep only proven keywords.",
                    'Priority': '🔴'
                })

            # Zero sales
            if camp_sales == 0 and camp_spend > 20:
                structure_recs.append({
                    'Campaign': camp_name, 'Spend': camp_spend, 'Sales': camp_sales,
                    'ACOS': "N/A",
                    'Issue': "Zero sales",
                    'Recommendation': "PAUSE immediately. Review targeting.",
                    'Priority': '🔴'
                })

            # Brand defense high ACOS
            if ('brand' in name_lower or 'defense' in name_lower) and camp_acos > 0.30 and camp_spend > 20:
                structure_recs.append({
                    'Campaign': camp_name, 'Spend': camp_spend, 'Sales': camp_sales,
                    'ACOS': f"{camp_acos*100:.0f}%",
                    'Issue': f"Brand campaign ACOS {camp_acos*100:.0f}% (should be <20%)",
                    'Recommendation': "Check keyword cannibalization. Tighten match types. Review competitor bidding.",
                    'Priority': '🟠'
                })

        df_struct = pd.DataFrame(structure_recs) if structure_recs else pd.DataFrame()
        if len(df_struct) > 0 and 'Spend' in df_struct.columns:
            df_struct = df_struct.sort_values('Spend', ascending=False)

        if len(df_struct) > 0:
            st.dataframe(df_struct, use_container_width=True, height=400)
            export_sheets['Structure'] = df_struct

        # General recommendations
        st.markdown("### General Best Practices")
        st.markdown("""
        | # | Rule | Description |
        |---|---|---|
        | 1 | **Auto → Manual 졸업** | Auto에서 전환된 검색어 → Manual Exact로 이동. Auto에서 Negative Exact 처리. |
        | 2 | **매치타입 분리** | Exact (검증된 키워드, 높은 입찰) / Phrase (탐색, 중간) / Broad (리서치, 낮은 입찰) |
        | 3 | **Brand vs Non-Brand** | 브랜드 캠페인 ACOS 목표: 15-20%. 논브랜드: 40%. 절대 섞지 말 것. |
        | 4 | **PT 캠페인 분리** | Category targeting은 예산 소진 빠름. ASIN targeting으로 검증된 경쟁사만. |
        | 5 | **예산 재배분** | ACOS > 목표인 캠페인 → 수익 캠페인으로 예산 이동 |
        | 6 | **배치 최적화** | TOS 전환율 높으면 TOS bid adjustment 올리기 |
        """)
    else:
        st.warning("Search Term Report를 업로드하세요.")


# ═══════════════════════════════════════════════════
# TAB 5: QUICK WINS
# ═══════════════════════════════════════════════════
with tabs[4]:
    if df_st is not None:
        st.subheader("⚡ Quick Wins - 오늘 당장 할 것")

        quick_wins = []

        # 1. Campaigns to pause
        for camp_name, group in df.groupby(camp_col):
            camp_spend = group[spend_col].sum()
            camp_sales = group[sales_col].sum()
            if camp_sales == 0 and camp_spend > 20:
                quick_wins.append({
                    'Action': '🛑 PAUSE Campaign',
                    'Target': camp_name,
                    'Est. Savings': camp_spend,
                    'Priority': '🔴 URGENT'
                })

        # 2. Top negative keywords
        if 'df_neg' in dir() and len(df_neg) > 0:
            for _, row in df_neg[df_neg['Priority'] == '🔴 HIGH'].head(30).iterrows():
                quick_wins.append({
                    'Action': '🚫 Add Negative Exact',
                    'Target': f'"{row["Search Term"]}" in {str(row["Campaign"])[:35]}',
                    'Est. Savings': row['Spend'],
                    'Priority': '🔴 HIGH'
                })

        df_qw = pd.DataFrame(quick_wins)
        if len(df_qw) > 0 and 'Est. Savings' in df_qw.columns:
            df_qw = df_qw.sort_values('Est. Savings', ascending=False)

        if len(df_qw) > 0:
            total_savings = df_qw['Est. Savings'].sum()
            cols = st.columns(3)
            with cols[0]:
                st.markdown(metric_card("Total Actions", f"{len(df_qw)}"), unsafe_allow_html=True)
            with cols[1]:
                st.markdown(metric_card("Est. Savings", f"${total_savings:,.2f}", "good"), unsafe_allow_html=True)
            with cols[2]:
                new_acos = safe_div(total_spend - total_savings, total_sales) * 100
                st.markdown(metric_card("Projected ACOS", f"{new_acos:.1f}%",
                                       "good" if new_acos <= target_acos*100 else "warn"), unsafe_allow_html=True)

            st.dataframe(df_qw, use_container_width=True, height=500)
            export_sheets['Quick Wins'] = df_qw
    else:
        st.warning("Search Term Report를 업로드하세요.")


# ═══════════════════════════════════════════════════
# TAB 6: PLACEMENTS
# ═══════════════════════════════════════════════════
with tabs[5]:
    if df_place is not None:
        st.subheader("📍 Placement Analysis")
        st.dataframe(df_place, use_container_width=True, height=500)
        export_sheets['Placements'] = df_place

        # Try to analyze if columns exist
        place_cols = df_place.columns.tolist()
        st.markdown("**Available columns:** " + ", ".join(place_cols))
    else:
        st.info("Placement Report를 업로드하면 배치별 성과 분석이 나옵니다.")


# ═══════════════════════════════════════════════════
# TAB 7: PRODUCTS
# ═══════════════════════════════════════════════════
with tabs[6]:
    if df_prod is not None:
        st.subheader("📦 Advertised Product Performance")
        st.dataframe(df_prod, use_container_width=True, height=500)
        export_sheets['Products'] = df_prod
    else:
        st.info("Advertised Product Report를 업로드하면 ASIN별 성과 분석이 나옵니다.")


# ═══════════════════════════════════════════════════
# TAB 8: BULK
# ═══════════════════════════════════════════════════
with tabs[7]:
    if df_bulk is not None:
        st.subheader("📋 Bulk Sheet - Campaign Structure")
        st.dataframe(df_bulk, use_container_width=True, height=500)
        export_sheets['Bulk Structure'] = df_bulk
    else:
        st.info("Bulk Sheet를 업로드하면 전체 캠페인 구조를 볼 수 있습니다.")


# ═══════════════════════════════════════════════════
# EXPORT
# ═══════════════════════════════════════════════════
st.markdown("---")
if export_sheets:
    excel_data = to_excel(export_sheets)
    st.download_button(
        label="📥 분석 결과 엑셀 다운로드",
        data=excel_data,
        file_name="Growus_PPC_Analysis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
