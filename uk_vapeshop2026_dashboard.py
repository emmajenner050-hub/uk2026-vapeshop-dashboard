import streamlit as st
import pandas as pd
import plotly.express as px
import re
import os

# ── 数据文件路径 ──────────────────────────────────────────────────────────────
DATA_PATH = os.path.join(os.path.dirname(__file__), "uk_shop_survey_template__0_.xlsx")

st.set_page_config(page_title="英国电子烟烟店市场调研看板 2026", layout="wide", page_icon="🇬🇧")

st.markdown("""
<style>
.kpi-card {
    background: linear-gradient(135deg,#1e3a5f,#2563eb);
    border-radius:12px;padding:18px 20px;color:#fff;text-align:center;
    box-shadow:0 4px 16px rgba(37,99,235,.25);
}
.kpi-card .v{font-size:2rem;font-weight:800;margin:4px 0;}
.kpi-card .l{font-size:.8rem;opacity:.85;letter-spacing:.5px;}
.sec{font-size:1rem;font-weight:700;color:#1e3a5f;
     border-left:4px solid #2563eb;padding-left:10px;margin:18px 0 8px;}
.tag-brand{display:inline-block;background:#dbeafe;color:#1e40af;
    border-radius:20px;padding:3px 12px;margin:3px 4px;font-size:.8rem;font-weight:600;}
.tag-flavor{display:inline-block;background:#fce7f3;color:#9d174d;
    border-radius:20px;padding:3px 12px;margin:3px 4px;font-size:.8rem;font-weight:600;}
.info-box{background:#f0f9ff;border:1px solid #bae6fd;border-radius:8px;
    padding:12px 16px;margin:8px 0;color:#0c4a6e;font-size:.88rem;}
.warn-box{background:#fef9c3;border:1px solid #fde047;border-radius:8px;
    padding:12px 16px;margin:8px 0;color:#713f12;font-size:.88rem;}
</style>
""", unsafe_allow_html=True)

# ── 品牌归一化 ────────────────────────────────────────────────────────────────
BRAND_MAP = {
    'elfbar':'Elfbar','elf bar':'Elfbar',
    'lost mary':'Lost Mary','lostmary':'Lost Mary',
    'hayati':'Hayati','haiyati':'Hayati',
    'ske':'SKE',
    'elux':'Elux','elux liquid':'Elux',
    'elf liquid':'Elfliq','elfliq':'Elfliq','efliq':'Elfliq',
    'pod salt':'Pod Salt',
    'bar juice':'Bar Juice','barjuice':'Bar Juice','bar juce':'Bar Juice',
    'ivg':'IVG',
    'riot':'Riot','nasty':'Nasty','dinner lady':'Dinner Lady',
    'geekvape':'GeekVape','geek vape':'GeekVape',
    'oxva':'Oxva','smok':'Smok','vaporesso':'Vaporesso',
    'aspire':'Aspire','uwell':'Uwell','enjoy':'Enjoy',
    'asin':'Asin','pixl':'Pixl',
}

def norm_brand(b):
    if pd.isna(b): return ''
    k = str(b).strip().lower().strip('; ')
    return BRAND_MAP.get(k, str(b).strip().title())

def split_brands(text):
    if pd.isna(text) or not str(text).strip(): return []
    return [norm_brand(x) for x in re.split(r'[;，,]+', str(text))
            if x.strip() and x.strip().lower() not in ('nan','none','')]

def split_flavors(text):
    """
    正确解析口味字段：
    - 支持 "brand: f1, f2" 或 "brand1: f1; brand2: f2" 多品牌段
    - 支持无品牌前缀的纯口味列表
    - 保留完整口味短语，title-case
    """
    if pd.isna(text) or not str(text).strip(): return []
    text = str(text).strip()
    flavors = []
    # 处理多品牌段：如 "haiyati: f1, f2; elux: f3"
    # 先按品牌段分割（检测 "word(s): " 模式）
    segments = re.split(r'(?<=[^:]);(?=\s*[A-Za-z\u4e00-\u9fa5][^:]*:)', text)
    for seg in segments:
        if ':' in seg:
            part = seg.split(':', 1)[1].strip()
        else:
            part = seg.strip()
        for f in re.split(r'[,;，]+', part):
            f = f.strip().strip(',;')
            if f and f.lower() not in ('nan','none',''):
                flavors.append(' '.join(w.capitalize() for w in f.split()))
    return [f for f in flavors if f]

def parse_price(s):
    if pd.isna(s) or not str(s).strip(): return None
    s = str(s)
    sm = re.search(r'(\d+)\s*ml', s, re.I)
    nm = re.search(r'(\d+)\s*mg', s, re.I)
    if not sm or not nm: return None
    nums = re.findall(r'[\d.]+', s.split(':', 1)[-1])
    if not nums: return None
    lo = float(nums[0])
    hi = float(nums[-1]) if len(nums) > 1 else lo
    return int(sm.group(1)), int(nm.group(1)), lo, hi

def split_semicolon(text):
    """拆分分号分隔的短语；英文长句保留完整，中文短语按分号/逗号拆"""
    if pd.isna(text) or not str(text).strip(): return []
    # 仅按中文分号、英文分号拆分，保留逗号（英文长句含逗号）
    parts = re.split(r'[;；]+', str(text))
    result = []
    for p in parts:
        p = p.strip().strip(',')
        if not p or len(p) <= 1:
            continue
        # 纯中文短语再按逗号/顿号细拆
        if re.search(r'[一-龥]', p):
            sub = re.split(r'[，,、]+', p)
            result.extend([s.strip() for s in sub if s.strip() and len(s.strip()) > 1])
        else:
            result.append(p)
    return result

@st.cache_data
def load_data(path):
    df = pd.read_excel(path, header=0)
    df = df.iloc[1:].reset_index(drop=True)
    df.columns = df.columns.str.strip()
    df.rename(columns={
        '调研日期':'date','调研人':'investigator','调研城市':'city',
        '门店名称':'shop_name','门店地址':'address','门店规模':'shop_scale',
        '是否连锁':'is_chain','推荐烟油产品':'recommended_eliquid',
        '推荐原因':'recommend_reason','最畅销电子烟类型':'top_device_type',
        '畅销开放式品牌':'brands_open','畅销一次性品牌':'brands_disposable',
        '畅销换弹式品牌':'brands_pod','畅销烟油品牌':'brands_eliquid',
        '畅销烟油品牌优点':'eliquid_adv','畅销烟油品牌缺点':'eliquid_dis',
        '最不受欢迎烟油品牌及原因':'eliquid_unpopular',
        '是否以本地品牌为主':'local_brands',
        '最畅销烟油口味':'top_flavors','常见包装规格(ml)':'pack_ml',
        '常见尼古丁含量(mg/ml)':'pack_mg','售价范围':'price_range',
        '店员最喜欢品牌+口味':'staff_fav','最在意口感点':'taste_point',
        '最在意口感优点':'taste_goodpoint','试用产品口味':'trial_flavor',
        '试用产品评价':'trial_comment','品牌竞争优势':'competitive_adv',
        '销售激励':'sales_incentive','激励详情':'incentive_detail',
        '接受返点机制':'accept_commission','返点金额范围':'commission_range',
        '销售限制':'sales_restriction','法规解释准确性':'regulation_accuracy',
        '补充信息':'notes'
    }, inplace=True)
    df['id'] = range(1, len(df)+1)
    df['date'] = pd.to_datetime(df['date'], errors='coerce').dt.date

    # ── 品牌长表 ──
    brand_rows = []
    for _, r in df.iterrows():
        for col, ptype in [('brands_open','开放式'),('brands_disposable','一次性'),
                           ('brands_pod','换弹式'),('brands_eliquid','烟油')]:
            for b in split_brands(r.get(col,'')):
                brand_rows.append({'shop_id':r['id'],'brand':b,'type':ptype,'city':r.get('city','')})
    brands = pd.DataFrame(brand_rows)

    # ── 推荐烟油长表 ──
    rec_rows = []
    for _, r in df.iterrows():
        reason = str(r.get('recommend_reason','')).strip() if pd.notna(r.get('recommend_reason','')) else '未填写'
        for b in split_brands(r.get('recommended_eliquid','')):
            rec_rows.append({'shop_id':r['id'],'brand':b,'reason':reason,'city':r.get('city','')})
    recs = pd.DataFrame(rec_rows)

    # ── 口味长表 ──
    flavor_rows = []
    for _, r in df.iterrows():
        cid = r.get('city','')
        for f in split_flavors(r.get('top_flavors','')):
            flavor_rows.append({'shop_id':r['id'],'flavor':f,'source':'店铺畅销','city':cid})
        for f in split_flavors(r.get('staff_fav','')):
            flavor_rows.append({'shop_id':r['id'],'flavor':f,'source':'店员喜好','city':cid})
        for f in split_flavors(r.get('trial_flavor','')):
            flavor_rows.append({'shop_id':r['id'],'flavor':f,'source':'试用口味','city':cid})
    flavors = pd.DataFrame(flavor_rows)

    # ── 口感优点长表（正确拆分英/中混合短语）──
    taste_rows = []
    for _, r in df.iterrows():
        for p in split_semicolon(r.get('taste_goodpoint','')):
            taste_rows.append({'shop_id':r['id'],'point':p,'city':r.get('city','')})
    taste_good = pd.DataFrame(taste_rows)

    # ── 竞争优势长表 ──
    adv_rows = []
    for _, r in df.iterrows():
        for p in split_semicolon(r.get('competitive_adv','')):
            adv_rows.append({'shop_id':r['id'],'adv':p,'city':r.get('city','')})
    advs = pd.DataFrame(adv_rows)

    # ── 价格长表 ──
    price_rows = []
    for _, r in df.iterrows():
        p = parse_price(r.get('price_range',''))
        if p:
            ml,mg,lo,hi = p
            price_rows.append({'shop_id':r['id'],'city':r.get('city',''),
                                'ml':ml,'mg':mg,'price_lo':lo,'price_hi':hi,
                                'price_mid':round((lo+hi)/2,2),'shop_name':r.get('shop_name','')})
    prices = pd.DataFrame(price_rows)

    return df, brands, recs, flavors, taste_good, advs, prices

# ── 图表基础样式 ──────────────────────────────────────────────────────────────
CL = px.colors.qualitative.Bold
BASE = dict(paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
            font=dict(family='Arial',size=12), margin=dict(l=10,r=10,t=40,b=10))

def hbar(df, x, y, title, color_scale='Blues', height=None):
    df = df.sort_values(x)
    kw = dict(height=height) if height else {}
    fig = px.bar(df, x=x, y=y, orientation='h', color=x,
                 color_continuous_scale=color_scale, text=x, **kw)
    fig.update_layout(**BASE, title=title, showlegend=False,
                      yaxis={'categoryorder':'array','categoryarray':df[y].tolist()},
                      coloraxis_showscale=False)
    fig.update_traces(textposition='outside')
    return fig

# ── 加载数据 ──────────────────────────────────────────────────────────────────
if not os.path.exists(DATA_PATH):
    st.error(f"找不到数据文件：{DATA_PATH}")
    st.stop()

df, brands, recs, flavors, taste_good, advs, prices = load_data(DATA_PATH)

# ── 侧边栏筛选 ────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🇬🇧 UK 电子烟调研 2026")
    st.caption(f"📂 {os.path.basename(DATA_PATH)}")
    st.markdown("---")
    all_cities = sorted(df['city'].dropna().unique())
    sel_cities = st.multiselect("🏙️ 城区", all_cities, default=all_cities)
    all_inv = sorted(df['investigator'].dropna().unique())
    sel_inv = st.multiselect("👤 调研人", all_inv, default=all_inv)
    st.markdown("---")
    st.caption("数据来源：英国线下烟店调研 2026")

# ── 过滤 ──────────────────────────────────────────────────────────────────────
fdf = df[df['city'].isin(sel_cities) & df['investigator'].isin(sel_inv)].copy()
fids = set(fdf['id'])
fb   = brands[brands['shop_id'].isin(fids)]
fr   = recs[recs['shop_id'].isin(fids)]
ff   = flavors[flavors['shop_id'].isin(fids)]
ftg  = taste_good[taste_good['shop_id'].isin(fids)]
fav  = advs[advs['shop_id'].isin(fids)]
fp   = prices[prices['shop_id'].isin(fids)]

# ── 标题 & KPI ────────────────────────────────────────────────────────────────
st.markdown("# 🇬🇧 英国电子烟市场调研分析看板 2026")
st.markdown("---")

c1,c2,c3,c4,c5 = st.columns(5)
for col,val,label in [
    (c1, len(fdf),              "调研门店总数"),
    (c2, fdf['city'].nunique(), "覆盖城区数"),
    (c3, fdf['investigator'].nunique(), "调研人数"),
    (c4, fb['brand'].nunique(), "识别品牌数"),
    (c5, ff['flavor'].nunique(),"口味种类数"),
]:
    col.markdown(f'<div class="kpi-card"><div class="l">{label}</div>'
                 f'<div class="v">{val}</div></div>', unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
tabs = st.tabs(["📊 总览","🏆 品牌","🍭 口味与口感","💰 定价","🌍 城区对比",
                "🧪 试用反馈","⚖️ 法规与激励","📋 门店明细","💡 洞察与建议"])

# ─────────────────────────────────────────────────────── TAB 0 总览
with tabs[0]:
    c_l, c_r = st.columns(2)

    with c_l:
        st.markdown('<div class="sec">最畅销电子烟类型</div>', unsafe_allow_html=True)
        dev_all = []
        for v in fdf['top_device_type'].dropna():
            for d in re.split(r'[;；，,]+', str(v)):
                d = d.strip()
                if d: dev_all.append(d)
        if dev_all:
            dc = pd.Series(dev_all).value_counts().reset_index()
            dc.columns = ['类型','数量']
            fig = px.pie(dc, values='数量', names='类型', color_discrete_sequence=CL, hole=0.4)
            fig.update_layout(**BASE, showlegend=True)
            fig.update_traces(textposition='inside', textinfo='percent+label')
            st.plotly_chart(fig, use_container_width=True)

    with c_r:
        st.markdown('<div class="sec">各城区门店数量</div>', unsafe_allow_html=True)
        cc = fdf['city'].value_counts().reset_index()
        cc.columns = ['城区','门店数']
        fig = px.bar(cc, x='城区', y='门店数', color='城区',
                     color_discrete_sequence=CL, text='门店数')
        fig.update_layout(**BASE, showlegend=False)
        fig.update_traces(textposition='outside')
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec">推荐原因分布（原始值）</div>', unsafe_allow_html=True)
    if not fr.empty:
        rc = fr.drop_duplicates(subset=['shop_id','reason'])['reason'].value_counts().reset_index()
        rc.columns = ['推荐原因','门店数']
        fig = px.bar(rc, x='门店数', y='推荐原因', orientation='h',
                     color='推荐原因', color_discrete_sequence=CL, text='门店数')
        fig.update_layout(**BASE, showlegend=False,
                          yaxis={'categoryorder':'total ascending'})
        fig.update_traces(textposition='outside')
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec">调研人工作量</div>', unsafe_allow_html=True)
    wl = fdf.groupby(['investigator','city']).size().reset_index(name='门店数')
    fig = px.bar(wl, x='investigator', y='门店数', color='city',
                 color_discrete_sequence=CL, barmode='stack',
                 labels={'investigator':'调研人','city':'城区'})
    fig.update_layout(**BASE)
    st.plotly_chart(fig, use_container_width=True)

# ─────────────────────────────────────────────────────── TAB 1 品牌
with tabs[1]:
    st.markdown('<div class="sec">推荐烟油品牌排行（店员推荐次数）</div>', unsafe_allow_html=True)
    if not fr.empty:
        rc2 = fr['brand'].value_counts().head(15).reset_index()
        rc2.columns = ['品牌','推荐次数']
        st.plotly_chart(hbar(rc2,'推荐次数','品牌','推荐烟油品牌 Top 15'), use_container_width=True)

    c_l2, c_r2 = st.columns(2)
    with c_l2:
        st.markdown('<div class="sec">各类别畅销品牌 Top 10</div>', unsafe_allow_html=True)
        pt = st.selectbox("产品类型", ['一次性','开放式','换弹式','烟油'], key='pt')
        bc = fb[fb['type']==pt]['brand'].value_counts().head(10).reset_index()
        bc.columns = ['品牌','提及次数']
        if not bc.empty:
            st.plotly_chart(hbar(bc,'提及次数','品牌',f'{pt}品牌 Top 10','Purples'),
                            use_container_width=True)
        else:
            st.info("暂无数据")

    with c_r2:
        st.markdown('<div class="sec">品牌×类型热力图（Top 15 品牌）</div>', unsafe_allow_html=True)
        if not fb.empty:
            pivot = fb.groupby(['brand','type']).size().unstack(fill_value=0)
            top15 = pivot.sum(axis=1).nlargest(15).index
            fig = px.imshow(pivot.loc[top15], color_continuous_scale='Blues', aspect='auto',
                            labels=dict(x='产品类型',y='品牌',color='提及次数'))
            fig.update_layout(**BASE)
            st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec">品牌竞争优势（Treemap）</div>', unsafe_allow_html=True)
    if not fav.empty:
        avc = fav['adv'].value_counts().head(12).reset_index()
        avc.columns = ['竞争优势','次数']
        fig = px.treemap(avc, path=['竞争优势'], values='次数',
                         color='次数', color_continuous_scale='Blues')
        fig.update_layout(**{**BASE, 'margin':dict(l=0,r=0,t=30,b=0)})
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec">是否以本地品牌为主</div>', unsafe_allow_html=True)
    local = fdf['local_brands'].dropna()
    # 简化：是/否
    def yn(v):
        v = str(v).strip()
        if v.startswith('是'): return '是（本地品牌为主）'
        if v.startswith('否'): return '否'
        return v
    if not local.empty:
        lc = local.apply(yn).value_counts().reset_index()
        lc.columns = ['是否本地','门店数']
        fig = px.pie(lc, values='门店数', names='是否本地',
                     color_discrete_sequence=CL, hole=0.35)
        fig.update_layout(**BASE)
        fig.update_traces(textinfo='percent+label+value')
        st.plotly_chart(fig, use_container_width=True)

# ─────────────────────────────────────────────────────── TAB 2 口味与口感
with tabs[2]:
    src_sel = st.radio("口味来源", ['全部','店铺畅销','店员喜好','试用口味'], horizontal=True)
    ffl = ff if src_sel=='全部' else ff[ff['source']==src_sel]

    c_l3, c_r3 = st.columns([3,2])
    with c_l3:
        st.markdown('<div class="sec">热门口味 Top 20</div>', unsafe_allow_html=True)
        if not ffl.empty:
            flc = ffl['flavor'].value_counts().head(20).reset_index()
            flc.columns = ['口味','次数']
            st.plotly_chart(hbar(flc,'次数','口味','畅销口味 Top 20','RdPu',height=540),
                            use_container_width=True)
        else:
            st.info("暂无口味数据")

    with c_r3:
        st.markdown('<div class="sec">口感关注点</div>', unsafe_allow_html=True)
        tp = fdf['taste_point'].dropna()
        if not tp.empty:
            tpc = tp.value_counts().reset_index()
            tpc.columns = ['口感点','次数']
            fig = px.pie(tpc, values='次数', names='口感点',
                         color_discrete_sequence=CL, hole=0.35)
            fig.update_layout(**BASE)
            fig.update_traces(textinfo='percent+label+value')
            st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="sec">口感优点提及（完整短语）</div>', unsafe_allow_html=True)
        if not ftg.empty:
            tgc = ftg['point'].value_counts().head(12).reset_index()
            tgc.columns = ['口感优点','次数']
            st.plotly_chart(hbar(tgc,'次数','口感优点','口感优点 Top 12','Purples'),
                            use_container_width=True)
        else:
            st.info("暂无口感优点数据")

    st.markdown('<div class="sec">各城区热门口味对比（Top 10 口味）</div>', unsafe_allow_html=True)
    if not ff.empty and len(sel_cities) > 1:
        top_fl = ff['flavor'].value_counts().head(10).index.tolist()
        cf = ff[ff['flavor'].isin(top_fl)].groupby(['city','flavor']).size().reset_index(name='次数')
        if not cf.empty:
            fig = px.bar(cf, x='flavor', y='次数', color='city', barmode='group',
                         color_discrete_sequence=CL,
                         labels={'flavor':'口味','city':'城区'})
            fig.update_layout(**BASE, xaxis_tickangle=-30, height=380)
            st.plotly_chart(fig, use_container_width=True)

# ─────────────────────────────────────────────────────── TAB 3 定价
with tabs[3]:
    if fp.empty:
        st.info("暂无可解析的价格数据")
    else:
        c1p,c2p,c3p = st.columns(3)
        c1p.metric("最低价", f"£{fp['price_lo'].min():.2f}")
        c2p.metric("平均价", f"£{fp['price_mid'].mean():.2f}")
        c3p.metric("最高价", f"£{fp['price_hi'].max():.2f}")

        st.markdown('<div class="sec">各城区价格分布（箱线图）</div>', unsafe_allow_html=True)
        fig = px.box(fp, x='city', y='price_mid', color='city',
                     color_discrete_sequence=CL, points='all',
                     hover_data=['price_lo','price_hi','shop_name'],
                     labels={'city':'城区','price_mid':'均价 (£)'})
        fig.update_layout(**BASE)
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="sec">价格区间门店分布</div>', unsafe_allow_html=True)
        bins   = [0, 2.5, 3.0, 3.5, 4.0, 4.5, 99]
        labels = ['≤£2.50','£2.50–3.00','£3.00–3.50','£3.50–4.00','£4.00–4.50','>£4.50']
        fp2 = fp.copy()
        fp2['区间'] = pd.cut(fp2['price_mid'], bins=bins, labels=labels)
        bc2 = fp2['区间'].value_counts().sort_index().reset_index()
        bc2.columns = ['价格区间','门店数']
        fig = px.bar(bc2, x='价格区间', y='门店数', color='价格区间',
                     color_discrete_sequence=CL, text='门店数')
        fig.update_layout(**BASE, showlegend=False)
        fig.update_traces(textposition='outside')
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="sec">价格明细</div>', unsafe_allow_html=True)
        st.dataframe(
            fp[['shop_name','city','ml','mg','price_lo','price_hi','price_mid']]
            .rename(columns={'shop_name':'门店','city':'城区','ml':'规格(ml)',
                             'mg':'尼古丁(mg/ml)','price_lo':'最低(£)',
                             'price_hi':'最高(£)','price_mid':'均价(£)'}),
            use_container_width=True, hide_index=True
        )

# ─────────────────────────────────────────────────────── TAB 4 城区对比
with tabs[4]:
    st.markdown('<div class="sec">城区 × Top 10 品牌 提及热力图（一次性 & 烟油）</div>', unsafe_allow_html=True)
    if not fb.empty:
        fb_hm2 = fb[fb['type'].isin(['一次性', '烟油'])]
        if not fb_hm2.empty:
            top10b = fb_hm2['brand'].value_counts().head(10).index
            mat = fb_hm2[fb_hm2['brand'].isin(top10b)].groupby(['city','brand']).size().unstack(fill_value=0)
            fig = px.imshow(mat, color_continuous_scale='Blues', aspect='auto',
                            labels=dict(x='品牌',y='城区',color='提及次数'))
            fig.update_layout(**BASE)
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("暂无一次性或烟油品牌数据")

    for city in sel_cities:
        st.markdown(f"### {city}")
        city_ids = set(fdf[fdf['city']==city]['id'])

        # 推荐品牌 top5
        city_rec = fr[fr['city']==city]['brand'].value_counts().head(5)
        if not city_rec.empty:
            tags = ''.join([f'<span class="tag-brand">{b}({n})</span>'
                            for b,n in city_rec.items()])
            st.markdown(f"**推荐烟油品牌：** {tags}", unsafe_allow_html=True)

        # 热门口味 top5
        city_fl = ff[ff['city']==city]['flavor'].value_counts().head(5)
        if not city_fl.empty:
            tags = ''.join([f'<span class="tag-flavor">{f}({n})</span>'
                            for f,n in city_fl.items()])
            st.markdown(f"**热门口味：** {tags}", unsafe_allow_html=True)

        # 均价
        city_p = fp[fp['city']==city]['price_mid']
        if not city_p.empty:
            st.markdown(f"**均价：** £{city_p.mean():.2f}（范围 £{city_p.min():.2f}–£{city_p.max():.2f}）")
        st.markdown("---")

# ─────────────────────────────────────────────────────── TAB 5 试用反馈
with tabs[5]:
    trial = fdf[['shop_name','city','investigator','trial_flavor','trial_comment']].dropna(subset=['trial_flavor'])
    trial = trial[trial['trial_flavor'].str.strip()!='']
    st.metric("有试用记录的门店数", len(trial))

    if not trial.empty:
        tfl_all = []
        for v in trial['trial_flavor']:
            tfl_all.extend(split_flavors(v))
        if tfl_all:
            tfc = pd.Series(tfl_all).value_counts().reset_index()
            tfc.columns = ['试用口味','次数']
            st.plotly_chart(hbar(tfc,'次数','试用口味','试用口味频次','Greens'),
                            use_container_width=True)

        # 评价情感分类
        def sentiment(t):
            if pd.isna(t): return '无评价'
            t = str(t).lower()
            pos = ['good','great','like','nice','natural','best','不错','喜欢']
            neg = ['weak','bad','not like','差','弱']
            has_pos = any(p in t for p in pos)
            has_neg = any(n in t for n in neg)
            if has_pos and not has_neg: return '正面 👍'
            if has_neg: return '中性/负面 🤔'
            return '中性 🤔'

        trial2 = trial.copy()
        trial2['评价倾向'] = trial2['trial_comment'].apply(sentiment)
        sc = trial2['评价倾向'].value_counts().reset_index()
        sc.columns = ['评价倾向','次数']
        fig = px.pie(sc, values='次数', names='评价倾向',
                     color_discrete_sequence=['#22c55e','#f59e0b','#ef4444'], hole=0.35)
        fig.update_layout(**BASE, title='试用评价情感倾向')
        fig.update_traces(textinfo='percent+label+value')
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="sec">试用评价明细</div>', unsafe_allow_html=True)
        st.dataframe(
            trial2[['shop_name','city','investigator','trial_flavor','trial_comment','评价倾向']]
            .rename(columns={'shop_name':'门店','city':'城区','investigator':'调研人',
                             'trial_flavor':'试用口味','trial_comment':'评价'}),
            use_container_width=True, hide_index=True
        )
    else:
        st.info("当前筛选范围内暂无试用记录")

# ─────────────────────────────────────────────────────── TAB 6 法规与激励
with tabs[6]:
    c_l6, c_r6 = st.columns(2)

    with c_l6:
        st.markdown('<div class="sec">法规解释准确性</div>', unsafe_allow_html=True)
        reg = fdf['regulation_accuracy'].dropna()
        if not reg.empty:
            regc = reg.value_counts().reset_index()
            regc.columns = ['准确性','门店数']
            fig = px.pie(regc, values='门店数', names='准确性',
                         color_discrete_sequence=CL, hole=0.35)
            fig.update_layout(**BASE)
            fig.update_traces(textinfo='percent+label+value')
            st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="sec">销售限制要求</div>', unsafe_allow_html=True)
        restr = fdf['sales_restriction'].dropna()
        unique_r = [v for v in restr.unique() if str(v).strip()]
        if unique_r:
            for r in unique_r:
                st.markdown(f'<div class="warn-box">⚠️ {r}</div>', unsafe_allow_html=True)
        else:
            st.info("无销售限制记录")

    with c_r6:
        st.markdown('<div class="sec">销售激励情况</div>', unsafe_allow_html=True)
        inc = fdf['sales_incentive'].dropna()
        if not inc.empty:
            incc = inc.value_counts().reset_index()
            incc.columns = ['是否有激励','门店数']
            fig = px.pie(incc, values='门店数', names='是否有激励',
                         color_discrete_sequence=['#ef4444','#22c55e'], hole=0.35)
            fig.update_layout(**BASE, title='是否有销售激励')
            fig.update_traces(textinfo='percent+label+value')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("暂无销售激励数据")

        st.markdown('<div class="sec">接受返点机制</div>', unsafe_allow_html=True)
        # accept_commission 列在本批数据中全部为空，显示说明
        ac = fdf['accept_commission'].dropna()
        ac_filled = ac[ac.astype(str).str.strip().isin(['是','否','yes','no','Yes','No'])]
        if not ac_filled.empty:
            acc = ac_filled.value_counts().reset_index()
            acc.columns = ['是否接受返点','门店数']
            fig = px.pie(acc, values='门店数', names='是否接受返点',
                         color_discrete_sequence=['#22c55e','#ef4444'], hole=0.35)
            fig.update_layout(**BASE)
            fig.update_traces(textinfo='percent+label+value')
            st.plotly_chart(fig, use_container_width=True)
        else:
            # 销售激励全部为"否"，推断返点情况
            st.markdown(
                '<div class="info-box">ℹ️ 本批调研门店「接受返点机制」均未单独填写。'
                '结合「销售激励」字段：<b>全部门店均填写"否"</b>，'
                '表明本批受访门店不接受任何形式的销售返点或激励机制。</div>',
                unsafe_allow_html=True
            )
            # 显示销售激励原始值作为依据
            if not inc.empty:
                incc2 = inc.value_counts().reset_index()
                incc2.columns = ['销售激励','门店数']
                st.dataframe(incc2, use_container_width=True, hide_index=True)

        st.markdown('<div class="sec">返点金额范围</div>', unsafe_allow_html=True)
        cr = fdf['commission_range'].dropna()
        cr_filled = cr[cr.astype(str).str.strip() != '']
        if not cr_filled.empty:
            for v in cr_filled.unique():
                st.write(f"- {v}")
        else:
            st.info("本批数据无返点金额记录（与门店拒绝返点一致）")

# ─────────────────────────────────────────────────────── TAB 7 门店明细
with tabs[7]:
    st.markdown('<div class="sec">门店完整记录</div>', unsafe_allow_html=True)
    disp_cols = ['city','shop_name','investigator','date','recommended_eliquid',
                 'top_device_type','top_flavors','price_range',
                 'competitive_adv','regulation_accuracy']
    exist = [c for c in disp_cols if c in fdf.columns]
    st.dataframe(
        fdf[exist].rename(columns={
            'city':'城区','shop_name':'门店','investigator':'调研人','date':'日期',
            'recommended_eliquid':'推荐烟油','top_device_type':'畅销品类',
            'top_flavors':'畅销口味','price_range':'售价范围',
            'competitive_adv':'竞争优势','regulation_accuracy':'法规准确性'
        }),
        use_container_width=True, hide_index=True, height=460
    )

# ─────────────────────────────────────────────────────── TAB 8 洞察与建议
with tabs[8]:
    top_rec  = fr['brand'].value_counts().head(3).index.tolist() if not fr.empty else []
    top_disp = fb[fb['type']=='一次性']['brand'].value_counts().head(3).index.tolist() if not fb.empty else []
    top_fl5  = ff['flavor'].value_counts().head(5).index.tolist() if not ff.empty else []
    avg_p    = fp['price_mid'].mean() if not fp.empty else None
    top_tp   = fdf['taste_point'].dropna().mode().iloc[0] if not fdf['taste_point'].dropna().empty else '香气'

    st.markdown('<div class="sec">核心调研结论</div>', unsafe_allow_html=True)
    insights = [
        f"🏪 **覆盖范围**：共 {len(fdf)} 家门店，{fdf['city'].nunique()} 个城区，{fdf['investigator'].nunique()} 名调研人员。",
        f"🏆 **最被推荐烟油品牌**：{'、'.join(top_rec) if top_rec else '—'}",
        f"🔥 **一次性设备畅销品牌**：{'、'.join(top_disp) if top_disp else '—'}，一次性品类占据绝对主导。",
        f"🍭 **热门口味 Top 5**：{'、'.join(top_fl5) if top_fl5 else '—'}",
        f"👁 **核心口感关注点**：店员/消费者最在意「{top_tp}」，其次为凉感体验。",
    ]
    if avg_p:
        insights.append(f"💰 **主流价格带**：10ml/20mg 均价约 £{avg_p:.2f}，集中在 £2.50–£4.00。")
    insights += [
        "🚫 **返点与激励**：本批全部受访门店均不接受销售返点或激励机制，品牌自然动销是主要方式。",
        "⚖️ **法规合规**：全部门店法规解释准确，TPD 合规意识强；销售限制核心为包装须标注规格、成分、健康警示及禁售未成年人。",
    ]
    for ins in insights:
        st.markdown(f'<div class="info-box">{ins}</div>', unsafe_allow_html=True)

    st.markdown('<div class="sec">业务行动建议</div>', unsafe_allow_html=True)
    st.markdown("""
| 维度 | 建议 |
|------|------|
| **产品开发** | 重点布局柠檬青柠、蓝莓冰、薄荷/清凉、车厘子冰、蓝莓覆盆子等高频口味；主推 10ml / 20mg 尼古丁盐 |
| **香气策略** | 店员强调"香气自然、果味还原度高、清凉感清新"——天然香气是核心卖点，避免化学合成感 |
| **定价定位** | 主流零售价 **£2.99–£3.99**；曼彻斯特等次级市场可下探至 £2.50 |
| **渠道拓展** | 聚焦独立门店；依托品牌铺货效应 + 批发商推进，无需返点激励 |
| **包装合规** | 必须完整标注：TPD 警告语、尼古丁含量、成分禁令、健康警示、禁售 18 岁以下标识 |
| **试用策略** | 薄荷、柠檬酸橙、黑加仑柠檬水获得正面试用反馈，优先列为进店试用 SKU |
| **竞品防御** | Hayati / SKE / Lost Mary 品牌壁垒明显，建议从细分口味或特色凉感切入差异化竞争 |
""")