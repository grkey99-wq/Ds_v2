# app.py
# 어울링 공공자전거 심층 대시보드 (Excel 업로드 버전)
# 색상 팔레트
PALETTE = {
    "tertiary": "#F1F8F1",
    "primary":  "#D9B526",
    "secondary":"#164B5F",
    "alert":    "#25ABD9",
    "ink":      "#0f172a",
    "muted":    "#64748b",
    "border":   "#e5e7eb",
}

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from streamlit_folium import st_folium
import folium
from io import BytesIO

st.set_page_config(
    page_title="어울링 공공자전거 심층 대시보드 (Excel)",
    layout="wide",
    page_icon="🚲"
)

# -----------------------------
# 스타일 (간단 테마)
# -----------------------------
st.markdown(
    f"""
    <style>
    .main {{
        background: linear-gradient(180deg, {PALETTE["tertiary"]}, #ffffff 180px);
    }}
    .metric-label {{
        color: {PALETTE["muted"]};
        font-size: 12px;
    }}
    .metric-value {{
        font-weight: 800; font-size: 22px; color: {PALETTE["ink"]};
    }}
    .stMetric > div > div {{
        background: #fff; border:1px dashed {PALETTE["border"]}; border-radius:12px; padding:8px 12px;
    }}
    </style>
    """,
    unsafe_allow_html=True
)

# -----------------------------
# 유틸 함수
# -----------------------------
def human(n):
    try:
        return f"{int(n):,}"
    except:
        try:
            return f"{float(n):,.0f}"
        except:
            return "-"

def pick_first(cols, candidates):
    for c in candidates:
        if c in cols:
            return c
    return None

def to_datetime_safe(s):
    # pandas가 자동 파싱하도록 위임 (Excel 직렬값 포함)
    return pd.to_datetime(s, errors="coerce")

def is_weekend(series_datetime):
    # 일: 6, 토: 5 (pandas weekday: Monday 0 ~ Sunday 6)
    return series_datetime.dt.weekday.isin([5,6])

def load_excel_to_dict(file_bytes) -> dict:
    # 모든 시트를 DataFrame으로 읽어서 dict 반환
    xls = pd.ExcelFile(file_bytes)
    sheets = {}
    for name in xls.sheet_names:
        try:
            sheets[name] = xls.parse(name)
        except Exception:
            pass
    return sheets

def ensure_numeric(df, cols):
    for c in cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df

def region_color(region: str):
    # 결정론적 색상 할당 (secondary, primary, alert, 회색)
    palette = [PALETTE["secondary"], PALETTE["primary"], PALETTE["alert"], "#6b7280", "#8b5cf6"]
    h = sum(ord(ch) for ch in str(region))
    return palette[h % len(palette)]

# -----------------------------
# 사이드바 - 데이터 업로드/매핑
# -----------------------------
st.sidebar.header("📥 엑셀 업로드 / 시트 매핑")

wb_file = st.sidebar.file_uploader("통합 엑셀 파일(.xlsx/.xls)", type=["xlsx", "xls"])
sheets_dict = {}

if wb_file:
    sheets_dict = load_excel_to_dict(wb_file)

st.sidebar.caption("또는 개별 엑셀 파일 업로드")
usage_file   = st.sidebar.file_uploader("이용현황 엑셀", type=["xlsx", "xls"], key="u")
station_file = st.sidebar.file_uploader("대여소현황 엑셀", type=["xlsx", "xls"], key="s")
monthly_file = st.sidebar.file_uploader("이용정보(월별) 엑셀", type=["xlsx", "xls"], key="m")

# 데모 데이터 버튼
use_demo = st.sidebar.toggle("데모 데이터 사용", value=not(bool(wb_file or usage_file or station_file or monthly_file)))
if use_demo:
    # 아주 작은 샘플 (시연용)
    monthly = pd.DataFrame([
        {"대여소번호":"SJ_00420","대여소 이름":"가람동_세종이마트앞","4월 대여 건수":740,"5월 대여 건수":890,"6월 대여 건수":772,"7월 대여 건수":731,"총 대여 건수":3133,"위도":36.470509,"경도":127.251684,"POI_500m":24},
        {"대여소번호":"SJ_00550","대여소 이름":"가람동_세종중부발전(입구)","4월 대여 건수":47,"5월 대여 건수":41,"6월 대여 건수":37,"7월 대여 건수":21,"총 대여 건수":146,"위도":36.466008,"경도":127.247185,"POI_500m":6},
        {"대여소번호":"SJ_00455","대여소 이름":"가람동_지역난방공사 앞","4월 대여 건수":123,"5월 대여 건수":146,"6월 대여 건수":163,"7월 대여 건수":151,"총 대여 건수":583,"위도":36.465209,"경도":127.245724,"POI_500m":12},
        {"대여소번호":"SJ_00117","대여소 이름":"고운동_ 침례교회앞","4월 대여 건수":9,"5월 대여 건수":17,"6월 대여 건수":16,"7월 대여 건수":11,"총 대여 건수":53,"위도":36.517593,"경도":127.231787,"POI_500m":1},
        {"대여소번호":"SJ_00436","대여소 이름":"고운동_가락 111동","4월 대여 건수":207,"5월 대여 건수":218,"6월 대여 건수":295,"7월 대여 건수":212,"총 대여 건수":932,"위도":36.504293,"경도":127.234777,"POI_500m":15},
    ])
    stations = pd.DataFrame([
        {"대여소 아이디":"SJ_00420","대여소 이름":"가람동_세종이마트앞","권역":"가람동","위도":36.470509,"경도":127.251684},
        {"대여소 아이디":"SJ_00550","대여소 이름":"가람동_세종중부발전(입구)","권역":"가람동","위도":36.466008,"경도":127.247185},
        {"대여소 아이디":"SJ_00455","대여소 이름":"가람동_지역난방공사 앞","권역":"가람동","위도":36.465209,"경도":127.245724},
        {"대여소 아이디":"SJ_00117","대여소 이름":"고운동_ 침례교회앞","권역":"고운동","위도":36.517593,"경도":127.231787},
        {"대여소 아이디":"SJ_00436","대여소 이름":"고운동_가락 111동","권역":"고운동","위도":36.504293,"경도":127.234777},
    ])
    usage = pd.DataFrame([
        {"시작대여일자":"2022-06-01T07:12:00","주행거리":1450,"주행시간":9,"시작 대여소":"SJ_00420"},
        {"시작대여일자":"2022-06-01T08:05:00","주행거리":980,"주행시간":7,"시작 대여소":"SJ_00420"},
        {"시작대여일자":"2022-06-02T18:21:00","주행거리":2100,"주행시간":13,"시작 대여소":"SJ_00455"},
        {"시작대여일자":"2022-06-04T11:30:00","주행거리":3500,"주행시간":26,"시작 대여소":"SJ_00436"},
        {"시작대여일자":"2022-06-05T21:10:00","주행거리":5200,"주행시간":35,"시작 대여소":"SJ_00550"},
    ])
else:
    # 통합 엑셀에서 선택 or 개별 파일에서 로드
    if sheets_dict:
        st.sidebar.subheader("시트 매핑")
        usage_sheet   = st.sidebar.selectbox("이용현황 시트", list(sheets_dict.keys()), index=0)
        station_sheet = st.sidebar.selectbox("대여소현황 시트", list(sheets_dict.keys()), index=min(1, len(sheets_dict)-1))
        monthly_sheet = st.sidebar.selectbox("이용정보(월별) 시트", list(sheets_dict.keys()), index=min(2, len(sheets_dict)-1))

        usage   = sheets_dict.get(usage_sheet, pd.DataFrame())
        stations= sheets_dict.get(station_sheet, pd.DataFrame())
        monthly = sheets_dict.get(monthly_sheet, pd.DataFrame())
    else:
        usage   = load_excel_to_dict(usage_file).popitem()[1] if usage_file else pd.DataFrame()
        stations= load_excel_to_dict(station_file).popitem()[1] if station_file else pd.DataFrame()
        monthly = load_excel_to_dict(monthly_file).popitem()[1] if monthly_file else pd.DataFrame()

# -----------------------------
# 컬럼 매핑 (권역/조인/시간)
# -----------------------------
st.sidebar.subheader("컬럼 매핑")
s_cols = list(stations.columns)
m_cols = list(monthly.columns)
u_cols = list(usage.columns)

region_col  = st.sidebar.selectbox("권역 컬럼(대여소현황)", s_cols, index=s_cols.index("권역") if "권역" in s_cols else 0) if len(s_cols)>0 else None
join_m_col  = st.sidebar.selectbox("조인 키(월별 → 대여소현황)", m_cols, index=m_cols.index("대여소번호") if "대여소번호" in m_cols else 0) if len(m_cols)>0 else None
join_s_col  = st.sidebar.selectbox("조인 키(대여소현황)", s_cols, index=s_cols.index("대여소 아이디") if "대여소 아이디" in s_cols else 0) if len(s_cols)>0 else None
time_col    = st.sidebar.selectbox("시간 컬럼(이용현황)", u_cols, index=u_cols.index("시작대여일자") if "시작대여일자" in u_cols else 0) if len(u_cols)>0 else None

# -----------------------------
# KPI 계산
# -----------------------------
def compute_kpis(monthly_df, stations_df, usage_df):
    total = pd.to_numeric(monthly_df.get("총 대여 건수", pd.Series(dtype=float)), errors="coerce").sum()
    stn_count = len(stations_df) if not stations_df.empty else len(monthly_df)
    avg_dist = pd.to_numeric(usage_df.get("주행거리", pd.Series(dtype=float)), errors="coerce").mean()
    avg_time = pd.to_numeric(usage_df.get("주행시간", pd.Series(dtype=float)), errors="coerce").mean()
    return total, stn_count, avg_dist, avg_time

# -----------------------------
# 본문 UI
# -----------------------------
st.title("🚲 어울링 공공자전거 심층 대시보드 (Excel)")

with st.expander("데이터 미리보기", expanded=False):
    st.write("**이용현황**", usage.head(10))
    st.write("**대여소현황**", stations.head(10))
    st.write("**이용정보(월별)**", monthly.head(10))

# KPI 영역
k1, k2, k3, k4 = st.columns(4)
total, stn_count, avg_dist, avg_time = compute_kpis(monthly, stations, usage)

with k1:
    st.metric("총 대여 건수", human(total))
with k2:
    st.metric("대여소 수", human(stn_count))
with k3:
    st.metric("평균 주행거리(m)", human(np.nan_to_num(avg_dist, nan=0)))
with k4:
    st.metric("평균 주행시간(분)", human(np.nan_to_num(avg_time, nan=0)))

st.divider()

# -----------------------------
# 권역별 비교
# -----------------------------
st.subheader("🏙️ 권역별 비교 — 총 이용량 vs 대여소 수")
if not stations.empty and not monthly.empty and region_col and join_m_col and join_s_col:
    # 스테이션: id -> region
    stations_lite = stations[[join_s_col, region_col]].copy()
    stations_lite.columns = ["ST_ID", "REGION"]

    mon = monthly.copy()
    mon["ST_ID"] = mon[join_m_col].astype(str)
    mon["총 대여 건수"] = pd.to_numeric(mon.get("총 대여 건수", pd.Series(dtype=float)), errors="coerce")

    # region lookup
    reg_lookup = dict(zip(stations_lite["ST_ID"].astype(str), stations_lite["REGION"].astype(str)))
    mon["REGION"] = mon["ST_ID"].map(reg_lookup).fillna("기타")

    grp = mon.groupby("REGION").agg(총이용=("총 대여 건수","sum"), 대여소수=("ST_ID","nunique")).reset_index()

    fig = px.bar(
        grp, x="REGION", y=["총이용", "대여소수"],
        barmode="group",
        color_discrete_sequence=[PALETTE["secondary"], PALETTE["primary"]],
        title=None
    )
    fig.update_layout(xaxis_title="권역", yaxis_title="값", legend_title=None, margin=dict(l=10,r=10,t=10,b=10))
    st.plotly_chart(fig, use_container_width=True)
else:
    st.info("권역/조인 컬럼 매핑을 확인하세요.")

# -----------------------------
# 월별 총 대여 추세
# -----------------------------
st.subheader("📅 월별 총 대여 추세")
if not monthly.empty:
    keys = [c for c in ["4월 대여 건수","5월 대여 건수","6월 대여 건수","7월 대여 건수"] if c in monthly.columns]
    if keys:
        sums = monthly[keys].apply(pd.to_numeric, errors="coerce").sum()
        df_m = pd.DataFrame({"월": [k.replace(" 대여 건수","") for k in keys], "대여 건수": sums.values})
        fig2 = px.bar(df_m, x="월", y="대여 건수", color_discrete_sequence=[PALETTE["primary"]])
        fig2.update_layout(margin=dict(l=10,r=10,t=10,b=10))
        st.plotly_chart(fig2, use_container_width=True)
    else:
        st.info("월별 컬럼(4~7월)이 보이지 않습니다.")
else:
    st.info("이용정보(월별) 데이터가 비어 있습니다.")

# -----------------------------
# 지도 버블 맵
# -----------------------------
st.subheader("🗺️ 지도 버블 맵 — 버블 크기: 총 대여 건수, 색상: 권역")
if not monthly.empty:
    # 필요한 좌표 컬럼 확인
    lat_col = "위도" if "위도" in monthly.columns else None
    lon_col = "경도" if "경도" in monthly.columns else None
    if lat_col and lon_col:
        mon = monthly.copy()
        mon["총 대여 건수"] = pd.to_numeric(mon.get("총 대여 건수", pd.Series(dtype=float)), errors="coerce").fillna(0)
        mon["lat"] = pd.to_numeric(mon[lat_col], errors="coerce")
        mon["lon"] = pd.to_numeric(mon[lon_col], errors="coerce")

        # 권역 정보 결합(가능하면)
        if not stations.empty and join_m_col and join_s_col and region_col:
            st_lite = stations[[join_s_col, region_col]].copy()
            st_lite.columns = ["ST_ID", "REGION"]
            mon["ST_ID"] = mon[join_m_col].astype(str)
            mon["REGION"] = mon["ST_ID"].map(dict(zip(st_lite["ST_ID"].astype(str), st_lite["REGION"].astype(str)))).fillna("기타")
        else:
            mon["REGION"] = "권역정보없음"

        m = folium.Map(location=[mon["lat"].mean(), mon["lon"].mean()], zoom_start=11, tiles="cartodbpositron")
        for _, r in mon.dropna(subset=["lat","lon"]).iterrows():
            radius = max(6, np.sqrt(max(r["총 대여 건수"], 0)) * 0.9)
            color = region_color(r["REGION"])
            folium.CircleMarker(
                location=[r["lat"], r["lon"]],
                radius=radius,
                color=color,
                fill=True,
                fill_opacity=0.35,
                popup=folium.Popup(f"<b>{r.get('대여소 이름', r.get('대여소번호',''))}</b><br>총 대여 건수: {human(r['총 대여 건수'])}<br>권역: {r['REGION']}", max_width=250),
            ).add_to(m)
        st_folium(m, width=None)
    else:
        st.info("월별 데이터에 위도/경도 컬럼이 필요합니다.")
else:
    st.info("이용정보(월별) 데이터가 비어 있습니다.")

# -----------------------------
# 시간대별 이용량 (평일 vs 주말)
# -----------------------------
st.subheader("🕒 시간대별 이용량 — 평일 / 주말")
if not usage.empty and time_col in usage.columns:
    u = usage.copy()
    u["_dt"] = to_datetime_safe(u[time_col])
    u = u.dropna(subset=["_dt"])
    u["hour"] = u["_dt"].dt.hour
    u["weekend"] = is_weekend(u["_dt"])

    hourly_weekday = u.loc[~u["weekend"]].groupby("hour").size().reindex(range(24), fill_value=0)
    hourly_weekend = u.loc[u["weekend"]].groupby("hour").size().reindex(range(24), fill_value=0)

    df_hour = pd.DataFrame({
        "hour": list(range(24)),
        "평일": hourly_weekday.values,
        "주말": hourly_weekend.values
    })
    fig3 = px.line(df_hour, x="hour", y=["평일","주말"],
                   color_discrete_map={"평일":PALETTE["secondary"], "주말":PALETTE["alert"]})
    fig3.update_layout(xaxis=dict(dtick=1), margin=dict(l=10,r=10,t=10,b=10))
    st.plotly_chart(fig3, use_container_width=True)
else:
    st.info("이용현황 데이터 또는 시간 컬럼을 확인하세요.")

# -----------------------------
# 구간 비중 (출근/점심/퇴근/야간)
# -----------------------------
st.subheader("⏱️ 구간 비중 (출근/점심/퇴근/야간) — 평일 vs 주말")
if not usage.empty and time_col in usage.columns:
    u = usage.copy()
    u["_dt"] = to_datetime_safe(u[time_col])
    u = u.dropna(subset=["_dt"])
    u["hour"] = u["_dt"].dt.hour
    def seg(h):
        if 6 <= h < 9: return "출근"
        if 11 <= h < 14: return "점심"
        if 17 <= h < 20: return "퇴근"
        return "야간"
    u["seg"] = u["hour"].apply(seg)
    u["weekend"] = is_weekend(u["_dt"])

    blocks_w = u.loc[~u["weekend"]].groupby("seg").size()
    blocks_e = u.loc[u["weekend"]].groupby("seg").size()
    segs = ["출근","점심","퇴근","야간"]
    df_blocks = pd.DataFrame({
        "seg": segs,
        "평일": [blocks_w.get(s,0) for s in segs],
        "주말": [blocks_e.get(s,0) for s in segs]
    })
    fig4 = px.bar(df_blocks, x="seg", y=["평일","주말"], barmode="stack",
                  color_discrete_map={"평일":PALETTE["secondary"], "주말":PALETTE["alert"]})
    fig4.update_layout(margin=dict(l=10,r=10,t=10,b=10))
    st.plotly_chart(fig4, use_container_width=True)
else:
    st.info("이용현황 데이터 또는 시간 컬럼을 확인하세요.")

# -----------------------------
# 대여소 순위 (Top/Bottom 10)
# -----------------------------
st.subheader("🏁 대여소 순위 — TOP 10 vs BOTTOM 10")
if not monthly.empty:
    mon = monthly.copy()
    mon["총 대여 건수"] = pd.to_numeric(mon.get("총 대여 건수", pd.Series(dtype=float)), errors="coerce")
    mon = mon.dropna(subset=["총 대여 건수"])
    mon_sorted = mon.sort_values("총 대여 건수", ascending=False)
    top = mon_sorted.head(10)
    bottom = mon_sorted.tail(10).sort_values("총 대여 건수", ascending=True)

    # 합쳐서 y축에 표시
    rank_df = pd.concat([
        top.assign(구분="TOP 10"),
        bottom.assign(구분="BOTTOM 10")
    ])
    name_col = "대여소 이름" if "대여소 이름" in rank_df.columns else ("대여소번호" if "대여소번호" in rank_df.columns else rank_df.columns[0])
    fig5 = px.bar(
        rank_df,
        x="총 대여 건수",
        y=name_col,
        color="구분",
        orientation="h",
        color_discrete_map={"TOP 10":PALETTE["secondary"], "BOTTOM 10":PALETTE["primary"]},
        height=600
    )
    fig5.update_layout(margin=dict(l=10,r=10,t=10,b=10))
    st.plotly_chart(fig5, use_container_width=True)
else:
    st.info("이용정보(월별) 데이터가 비어 있습니다.")

# -----------------------------
# 저이용 원인 탐색 Scatter (선택)
# -----------------------------
st.subheader("📉 저이용 원인 탐색 — POI_500m vs 총 대여 건수")
if not monthly.empty and ("POI_500m" in monthly.columns or "poi_count_500m" in monthly.columns):
    key = "POI_500m" if "POI_500m" in monthly.columns else "poi_count_500m"
    mon = monthly.copy()
    mon["총 대여 건수"] = pd.to_numeric(mon.get("총 대여 건수", pd.Series(dtype=float)), errors="coerce")
    mon[key] = pd.to_numeric(mon[key], errors="coerce")
    mon = mon.dropna(subset=["총 대여 건수", key])

    fig6 = px.scatter(
        mon, x=key, y="총 대여 건수",
        hover_name=("대여소 이름" if "대여소 이름" in mon.columns else "대여소번호"),
        color_discrete_sequence=[PALETTE["alert"]],
    )
    fig6.update_layout(margin=dict(l=10,r=10,t=10,b=10), xaxis_title="POI_500m", yaxis_title="총 대여 건수")
    st.plotly_chart(fig6, use_container_width=True)
else:
    st.info("월별 데이터에 POI_500m 열이 없으면 이 그래프는 생략됩니다.")
