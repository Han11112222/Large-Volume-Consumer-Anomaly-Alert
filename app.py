import io
import json
import os
import re
import random
from pathlib import Path
from typing import Dict, Optional, Tuple

import numpy as np
import pandas as pd
import matplotlib as mpl
import plotly.graph_objects as go
import pydeck as pdk
import requests
import streamlit as st

try:
    from github import Github
    HAS_GITHUB = True
except ImportError:
    HAS_GITHUB = False


def set_korean_font():
    try:
        ttf = Path(__file__).parent / "NanumGothic-Regular.ttf"
        if ttf.exists():
            mpl.font_manager.fontManager.addfont(str(ttf))
            mpl.rcParams["font.family"] = "NanumGothic"
            mpl.rcParams["axes.unicode_minus"] = False
    except Exception:
        pass

set_korean_font()
st.set_page_config(page_title="대용량 수요처 이상 감지 대시보드", layout="wide")

# ─────────────────────────────────────────────────────────
# 접속 비밀번호 (첫 화면 로그인)
# ─────────────────────────────────────────────────────────
APP_PASSWORD = "cbm1234"

if not st.session_state.get("authenticated", False):
    st.title("🔒 대용량 수요처 이상 감지 대시보드")
    st.caption("접속하려면 비밀번호를 입력하세요.")
    with st.form("login_form"):
        _pw_input = st.text_input("비밀번호", type="password", key="login_pw")
        _login_clicked = st.form_submit_button("로그인", type="primary")
    if _login_clicked:
        if _pw_input == APP_PASSWORD:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("비밀번호가 올바르지 않습니다.")
    st.stop()

DEFAULT_SALES_XLSX = "판매량(계획_실적).xlsx"
REPO_NAME = "Han11112222/quarterly-sales-report"
GITHUB_RAW_BASE = f"https://raw.githubusercontent.com/{REPO_NAME}/main"
COMMENT_DB_FILE = "report_comments_db.json"

USE_COL_TO_GROUP: Dict[str, str] = {
    "취사용": "가정용", "개별난방용": "가정용", "중앙난방용": "가정용", "자가열전용": "가정용",
    "일반용": "영업용",
    "업무난방용": "업무용", "냉방용": "업무용", "주한미군": "업무용",
    "산업용": "산업용",
    "수송용(CNG)": "수송용", "수송용(BIO)": "수송용",
    "열병합용": "열병합", "열병합용1": "열병합", "열병합용2": "열병합",
    "연료전지용": "연료전지", "열전용설비용": "열전용설비용",
}

COLOR_ACT = "rgba(0, 150, 255, 1)"
COLOR_PREV = "rgba(190, 190, 190, 1)"


# ─────────────────────────────────────────────────────────
# 코멘트 DB
# ─────────────────────────────────────────────────────────
def load_comments_db():
    if os.path.exists(COMMENT_DB_FILE):
        try:
            with open(COMMENT_DB_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_comments_db(db_data):
    try:
        with open(COMMENT_DB_FILE, "w", encoding="utf-8") as f:
            json.dump(db_data, f, ensure_ascii=False, indent=4)
    except Exception:
        pass
    if not HAS_GITHUB:
        return
    try:
        token = st.secrets["GITHUB_TOKEN"]
        if token:
            g = Github(token)
            repo = g.get_repo(REPO_NAME)
            content_string = json.dumps(db_data, ensure_ascii=False, indent=4)
            try:
                contents = repo.get_contents(COMMENT_DB_FILE)
                repo.update_file(contents.path, "Update comments", content_string, contents.sha)
            except Exception:
                repo.create_file(COMMENT_DB_FILE, "Create comments db", content_string)
    except Exception:
        pass


# ─────────────────────────────────────────────────────────
# 유틸
# ─────────────────────────────────────────────────────────
def clean_korean_finance_number(val):
    if pd.isna(val): return 0.0
    s = str(val).replace(",", "").strip()
    if not s: return 0.0
    if s.endswith("-"): s = "-" + s[:-1]
    elif s.startswith("(") and s.endswith(")"): s = "-" + s[1:-1]
    s = re.sub(r"[^\d\.-]", "", s)
    try: return float(s)
    except: return 0.0

def keyword_group(col: str) -> Optional[str]:
    c = str(col)
    if "열병합" in c: return "열병합"
    if "연료전지" in c: return "연료전지"
    if "수송용" in c: return "수송용"
    if "열전용" in c: return "열전용설비용"
    if c in ["산업용"]: return "산업용"
    if c in ["일반용"]: return "영업용"
    if any(k in c for k in ["취사용", "난방용", "자가열"]): return "가정용"
    if any(k in c for k in ["업무", "냉방", "주한미군"]): return "업무용"
    return None

def _clean_base(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Unnamed: 0" in out.columns: out = out.drop(columns=["Unnamed: 0"])
    out["연"] = pd.to_numeric(out["연"], errors="coerce").astype("Int64")
    out["월"] = pd.to_numeric(out["월"], errors="coerce").astype("Int64")
    return out

def make_long(plan_df: pd.DataFrame, actual_df: pd.DataFrame) -> pd.DataFrame:
    plan_df = _clean_base(plan_df)
    actual_df = _clean_base(actual_df)
    records = []
    for label, df in [("계획", plan_df), ("실적", actual_df)]:
        for col in df.columns:
            if col in ["연", "월"]: continue
            group = USE_COL_TO_GROUP.get(col)
            if group is None: group = keyword_group(col)
            if group is None: continue
            base = df[["연", "월"]].copy()
            base["그룹"] = group
            base["용도"] = col
            base["계획/실적"] = label
            base["값"] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
            records.append(base)
    if not records: return pd.DataFrame(columns=["연", "월", "그룹", "용도", "계획/실적", "값"])
    long_df = pd.concat(records, ignore_index=True)
    long_df = long_df.dropna(subset=["연", "월"])
    long_df["연"] = long_df["연"].astype(int)
    long_df["월"] = long_df["월"].astype(int)
    return long_df

def load_all_sheets(excel_bytes: bytes) -> Dict[str, pd.DataFrame]:
    try:
        xls = pd.ExcelFile(io.BytesIO(excel_bytes), engine="openpyxl")
        needed = ["계획_부피", "실적_부피", "계획_열량", "실적_열량"]
        out: Dict[str, pd.DataFrame] = {}
        for name in needed:
            if name in xls.sheet_names: out[name] = xls.parse(name)
        return out
    except Exception as e:
        st.warning(f"엑셀 파일 로드 오류: {e}")
        return {}

def build_long_dict(sheets: Dict[str, pd.DataFrame]) -> Dict[str, pd.DataFrame]:
    long_dict: Dict[str, pd.DataFrame] = {}
    if ("계획_부피" in sheets) and ("실적_부피" in sheets):
        long_dict["부피"] = make_long(sheets["계획_부피"], sheets["실적_부피"])
    if ("계획_열량" in sheets) and ("실적_열량" in sheets):
        long_dict["열량"] = make_long(sheets["계획_열량"], sheets["실적_열량"])
    return long_dict

_USE_COLS = {"고객명", "도로명주소", "용도", "상품명", "업종", "업종분류",
             "청구년월", "매출년월", "년월", "기준년월", "사용량(mj)", "사용량(m3)"}
_BIZ_PRODUCTS = ["냉난방용(업무)", "업무난방용", "주한미군"]


@st.cache_data(show_spinner=False, max_entries=2)
def load_repo_usage_csvs(repo_dir_str: str, files_sig: tuple) -> pd.DataFrame:
    """레포의 가정용외*.csv 를 한 번만 읽고 숫자 정리까지 끝낸 결과를 캐시.
    메모리 절약: 대시보드가 쓰는 열만 읽고, 분석 대상(산업용·업무용) 행만 남긴다."""
    csv_list = []
    for fp in files_sig:
        p = Path(repo_dir_str) / fp[0]
        temp_df = None
        for enc in ("utf-8-sig", "cp949"):
            try:
                temp_df = pd.read_csv(p, encoding=enc, thousands=',',
                                      usecols=lambda c: str(c).strip() in _USE_COLS)
                break
            except Exception:
                temp_df = None
        if temp_df is None:
            continue
        temp_df.columns = temp_df.columns.str.strip()
        if "용도" in temp_df.columns:
            keep = temp_df["용도"].isin(["산업용", "업무용"])
            if "상품명" in temp_df.columns:
                prod = temp_df["상품명"].astype(str).str.replace(r"\s+", "", regex=True)
                keep = keep | (prod == "산업용") | prod.isin(_BIZ_PRODUCTS)
            temp_df = temp_df[keep]
        csv_list.append(temp_df)
    if not csv_list:
        return pd.DataFrame()
    out = pd.concat(csv_list, ignore_index=True)
    for c in ("사용량(mj)", "사용량(m3)"):
        if c in out.columns:
            out[c] = out[c].apply(clean_korean_finance_number)
    return out


def load_safe_csv(file_bytes) -> pd.DataFrame:
    for enc in ["utf-8-sig", "cp949", "utf-8", "euc-kr"]:
        try:
            df = pd.read_csv(io.BytesIO(file_bytes), encoding=enc, thousands=',')
            df.columns = df.columns.str.strip()
            return df
        except Exception:
            pass
    return pd.DataFrame()

def get_coord_from_df(address: str, coord_df: pd.DataFrame) -> Tuple[float, float]:
    if pd.isna(address) or not str(address).strip():
        return None, None
    if not coord_df.empty and len(coord_df.columns) >= 3:
        clean_addr = re.sub(r'\(.*?\)', '', str(address))
        clean_addr = clean_addr.split(',')[0].strip()
        clean_addr_no_space = clean_addr.replace(" ", "")
        if clean_addr_no_space:
            addr_col = coord_df.columns[0]
            lat_col = coord_df.columns[1]
            lon_col = coord_df.columns[2]
            coord_addrs = coord_df[addr_col].astype(str).str.replace(" ", "", regex=False)
            mask = coord_addrs.str.contains(re.escape(clean_addr_no_space), na=False)
            match = coord_df[mask]
            if not match.empty:
                try:
                    return float(match.iloc[0][lat_col]), float(match.iloc[0][lon_col])
                except Exception:
                    pass
    lat = 35.8714 + random.uniform(-0.06, 0.06)
    lon = 128.6014 + random.uniform(-0.06, 0.06)
    return lat, lon

KAKAO_REST_API_KEY = "d9532fed7e56e09fe392c3482b915a20"

def get_kakao_route(start_lon, start_lat, end_lon, end_lat):
    url = "https://apis-navi.kakaomobility.com/v1/directions"
    headers = {"Authorization": f"KakaoAK {KAKAO_REST_API_KEY}"}
    params = {
        "origin": f"{start_lon},{start_lat}",
        "destination": f"{end_lon},{end_lat}",
        "priority": "RECOMMEND",
    }
    try:
        response = requests.get(url, headers=headers, params=params, timeout=5)
        if response.status_code == 200:
            res_json = response.json()
            path_coords = []
            if res_json.get("routes"):
                sections = res_json["routes"][0]["sections"]
                for section in sections:
                    for road in section["roads"]:
                        vertices = road["vertexes"]
                        for i in range(0, len(vertices), 2):
                            path_coords.append([vertices[i], vertices[i + 1]])
            return path_coords
        return None
    except Exception:
        return None

def build_route_html(start_lat, start_lon, stops, route_lonlat, stop_idx, dark=True):
    """동선 지도(출발지·방문 순서 번호·자동차 이동 애니메이션)를 Leaflet HTML 한 장으로 만든다.
    stops: [{'고객명','lat','lon','증감률(%)','도로명주소'}, ...] (방문 순서대로)
    route_lonlat: [[lon, lat], ...] 전체 경로 좌표,  stop_idx: 각 방문지가 경로 좌표에서 끝나는 위치(인덱스)"""
    pts, idx_map = [], []
    for lon, lat in route_lonlat:
        p = [round(float(lat), 5), round(float(lon), 5)]
        if not pts or pts[-1] != p:
            pts.append(p)
        idx_map.append(len(pts) - 1)
    if not pts:
        pts = [[float(start_lat), float(start_lon)]]
    if len(pts) < 2:
        pts.append(list(pts[0]))
    stops_json = []
    for n, (s, i) in enumerate(zip(stops, stop_idx), start=1):
        try:
            rate = round(float(s.get("증감률(%)", 0)), 1)
        except Exception:
            rate = 0.0
        stops_json.append({
            "n": n, "name": str(s.get("고객명", "")), "rate": rate,
            "addr": str(s.get("도로명주소", "")),
            "lat": float(s["lat"]), "lon": float(s["lon"]),
            "idx": idx_map[min(int(i), len(idx_map) - 1)] if idx_map else 0,
        })
    # 배경 지도: 기존 pydeck 지도와 같은 Carto 벡터 스타일(키 불필요). 실패하면 OSM 타일로 대체.
    style = ("https://basemaps.cartocdn.com/gl/dark-matter-gl-style/style.json" if dark
             else "https://basemaps.cartocdn.com/gl/positron-gl-style/style.json")
    data = {"start": {"lat": float(start_lat), "lon": float(start_lon)},
            "route": pts, "stops": stops_json, "style": style,
            "tile": "https://tile.openstreetmap.org/{z}/{x}/{y}.png", "dark": bool(dark)}
    data_js = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    return ROUTE_HTML_TEMPLATE.replace("__DATA__", data_js)


ROUTE_HTML_TEMPLATE = r"""<!DOCTYPE html>
<html><head><meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css"/>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/maplibre-gl@4.7.1/dist/maplibre-gl.css"/>
<script src="https://cdn.jsdelivr.net/npm/maplibre-gl@4.7.1/dist/maplibre-gl.js"></script>
<script src="https://cdn.jsdelivr.net/npm/@maplibre/maplibre-gl-leaflet@0.0.22/leaflet-maplibre-gl.js"></script>
<style>
html,body{margin:0;height:100%;font-family:"Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",sans-serif;}
#map{position:absolute;top:0;left:0;right:0;bottom:0;background:#111;}
#map.darkosm .leaflet-tile-pane{filter:invert(1) hue-rotate(180deg) brightness(.92) contrast(.9);}
.pin{display:flex;align-items:center;justify-content:center;border-radius:50%;font-weight:700;
     border:2px solid #fff;box-shadow:0 1px 5px rgba(0,0,0,.55);box-sizing:border-box;}
.pin.num{width:28px;height:28px;background:#ff5252;color:#fff;font-size:14px;}
.pin.num.visited{background:#2ecc71;}
.pin.start{width:40px;height:40px;background:#ffd600;font-size:21px;border-color:#000;box-shadow:0 0 0 4px rgba(255,214,0,.45),0 1px 5px rgba(0,0,0,.55);}
.startlbl{background:#ffd600;color:#000;border:1px solid #000;font-weight:700;font-size:12px;padding:2px 6px;}
#ctl{position:absolute;top:10px;right:10px;z-index:1000;background:rgba(255,255,255,.94);border-radius:8px;
     padding:7px 10px;font-size:13px;box-shadow:0 1px 6px rgba(0,0,0,.4);color:#222;}
#ctl button{font-size:13px;padding:4px 9px;margin-right:4px;border:1px solid #bbb;border-radius:6px;background:#fff;cursor:pointer;}
#ctl select{font-size:13px;}
#status{position:absolute;left:10px;bottom:22px;z-index:1000;background:rgba(0,0,0,.72);color:#fff;
        border-radius:8px;padding:7px 12px;font-size:13px;max-width:70%;line-height:1.45;}
#carwrap{width:26px;height:44px;filter:drop-shadow(0 2px 3px rgba(0,0,0,.6));}
</style></head><body>
<div id="map"></div>
<div id="ctl"><button id="play">⏸ 일시정지</button><button id="restart">↺ 처음부터</button>속도
<select id="spd"><option value="1">1x</option><option value="2">2x</option><option value="4">4x</option></select></div>
<div id="status"></div>
<script>
const DATA = __DATA__;
(function(){
if (typeof L === 'undefined') {
  document.body.innerHTML = '<div style="padding:20px;font-size:14px">지도 라이브러리를 불러오지 못했습니다. (cdnjs.cloudflare.com 접속 가능 여부를 확인해 주세요)</div>';
  return;
}
const START = DATA.start, ROUTE = DATA.route, STOPS = DATA.stops;
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

const map = L.map('map', {preferCanvas:true, zoomSnap:0.25});
const all = ROUTE.concat([[START.lat, START.lon]], STOPS.map(s => [s.lat, s.lon]));
map.fitBounds(L.latLngBounds(all), {padding:[55,55]});
let _fb = false;
function useFallbackTiles(){
  if (_fb) return; _fb = true;
  L.tileLayer(DATA.tile, {maxZoom:19, attribution:'&copy; OpenStreetMap'}).addTo(map);
  if (DATA.dark) document.getElementById('map').classList.add('darkosm');
}
map.attributionControl.addAttribution('&copy; OpenStreetMap &copy; CARTO');
try {
  if (typeof L.maplibreGL === 'function' && window.maplibregl) {
    const gl = L.maplibreGL({style: DATA.style}).addTo(map);
    const gm = gl.getMaplibreMap();
    let glOK = false;
    const glFail = () => { if (!glOK && !gm.isStyleLoaded() && !_fb) { try { map.removeLayer(gl); } catch(e){} useFallbackTiles(); } };
    gm.on('load', () => { glOK = true; });
    gm.on('error', (ev) => { console.warn('basemap', ev && ev.error && ev.error.message); setTimeout(glFail, 1500); });
    setTimeout(glFail, 8000);
  } else { useFallbackTiles(); }
} catch (e) { console.warn("basemap-exc " + e); useFallbackTiles(); }

L.polyline(ROUTE, {color:'#2ecc71', weight:4, opacity:0.35}).addTo(map);
const done = L.polyline([], {color:'#2ecc71', weight:5, opacity:0.95}).addTo(map);
const head = L.polyline([], {color:'#2ecc71', weight:5, opacity:0.95}).addTo(map);

// 출발지
L.marker([START.lat, START.lon], {
  icon: L.divIcon({className:'', html:'<div class="pin start">🏢</div>', iconSize:[40,40], iconAnchor:[20,20]}),
  zIndexOffset: 500
}).addTo(map).bindTooltip('🏢 대성에너지 서부지사 (출발)', {permanent:true, direction:'bottom', offset:[0,20], className:'startlbl'});

// 방문 순서 번호
const pins = STOPS.map(s => {
  const m = L.marker([s.lat, s.lon], {
    icon: L.divIcon({className:'', html:'<div class="pin num">'+s.n+'</div>', iconSize:[28,28], iconAnchor:[14,14]}),
    zIndexOffset: 400
  }).addTo(map);
  m.bindTooltip('<b>'+s.n+'번째 방문 · '+esc(s.name)+'</b><br>증감률 '+s.rate.toFixed(1)+'%<br><span style="font-size:11px;color:#666">'+esc(s.addr)+'</span>',
                {direction:'top', offset:[0,-14]});
  return m.getElement() ? m.getElement().firstChild : null;
});

// 자동차 아이콘 (위에서 본 모양, 진행 방향으로 회전)
const carSvg = '<svg width="26" height="44" viewBox="0 0 26 44">'
  + '<rect x="0" y="7" width="4" height="10" rx="1.5" fill="#111"/><rect x="22" y="7" width="4" height="10" rx="1.5" fill="#111"/>'
  + '<rect x="0" y="28" width="4" height="10" rx="1.5" fill="#111"/><rect x="22" y="28" width="4" height="10" rx="1.5" fill="#111"/>'
  + '<rect x="3" y="2" width="20" height="40" rx="9" fill="#ff3d3d" stroke="#fff" stroke-width="2"/>'
  + '<rect x="6.5" y="10" width="13" height="8" rx="2.5" fill="#1b2a38"/>'
  + '<rect x="6.5" y="28" width="13" height="6" rx="2.5" fill="#1b2a38"/>'
  + '<rect x="7" y="19.5" width="12" height="7" rx="2" fill="#ff8a8a"/></svg>';
const car = L.marker([START.lat, START.lon], {
  icon: L.divIcon({className:'', html:'<div id="carwrap">'+carSvg+'</div>', iconSize:[26,44], iconAnchor:[13,22]}),
  zIndexOffset: 1000, interactive: false
}).addTo(map);
const carEl = car.getElement().firstChild;

// 거리 계산
const R = 6371000, rad = Math.PI/180;
function hav(a,b){const dLat=(b[0]-a[0])*rad,dLon=(b[1]-a[1])*rad;
  const x=Math.sin(dLat/2)**2+Math.cos(a[0]*rad)*Math.cos(b[0]*rad)*Math.sin(dLon/2)**2;return 2*R*Math.asin(Math.sqrt(x));}
function bearing(a,b){const y=Math.sin((b[1]-a[1])*rad)*Math.cos(b[0]*rad);
  const x=Math.cos(a[0]*rad)*Math.sin(b[0]*rad)-Math.sin(a[0]*rad)*Math.cos(b[0]*rad)*Math.cos((b[1]-a[1])*rad);
  return Math.atan2(y,x)/rad;}
const D = [0];
for (let i=1;i<ROUTE.length;i++) D.push(D[i-1]+hav(ROUTE[i-1],ROUTE[i]));
const TOTAL = D[D.length-1] || 1;
const stopD = STOPS.map(s => D[Math.min(s.idx, D.length-1)]);
const SEC = Math.min(45, Math.max(14, TOTAL/1000*1.6));   // 1x 속도에서 전체 주행 시간(초)
const V = TOTAL / SEC;
const PAUSE = 1200;                                       // 방문지 도착 후 정차 시간(ms)

let seg = 0;
function posAt(s){
  while (seg < ROUTE.length-2 && D[seg+1] < s) seg++;
  const a = ROUTE[seg], b = ROUTE[seg+1] || a;
  const len = (D[seg+1]-D[seg]) || 1;
  const t = Math.min(1, Math.max(0, (s-D[seg])/len));
  return {p:[a[0]+(b[0]-a[0])*t, a[1]+(b[1]-a[1])*t], br:bearing(a,b), len:len};
}

const statusEl = document.getElementById('status');
const playBtn = document.getElementById('play');
let s=0, nextStop=0, pauseUntil=0, playing=true, mult=1, last=null, trailIdx=0, rot=0, fin=false, restartAt=0, needMoving=false;

function setMoving(){
  if (nextStop < STOPS.length)
    statusEl.innerHTML = '🚗 <b>'+STOPS[nextStop].n+'번째</b> '+esc(STOPS[nextStop].name)+' 방향으로 이동 중 ('+nextStop+'/'+STOPS.length+' 방문 완료)';
}
function place(dist){
  const r = posAt(dist);
  car.setLatLng(r.p);
  while (trailIdx < ROUTE.length && D[trailIdx] <= dist) { done.addLatLng(ROUTE[trailIdx]); trailIdx++; }
  head.setLatLngs([ROUTE[Math.max(0, trailIdx-1)], r.p]);
  if (r.len > 0.5) { const d=((r.br-rot+540)%360)-180; rot += d*0.2; carEl.style.transform='rotate('+rot+'deg)'; }
}
function reset(){
  s=0; nextStop=0; pauseUntil=0; trailIdx=0; seg=0; fin=false; needMoving=false;
  done.setLatLngs([]); head.setLatLngs([]);
  pins.forEach(p => { if (p) p.classList.remove('visited'); });
  place(0); setMoving();
}
function arrive(i){
  if (pins[i]) pins[i].classList.add('visited');
  statusEl.innerHTML = '📍 <b>'+STOPS[i].n+'번째</b> '+esc(STOPS[i].name)+' 도착 ('+(i+1)+'/'+STOPS.length+')';
  needMoving = (i+1 < STOPS.length);
}
function frame(ts){
  if (last === null) last = ts;
  let dt = (ts-last)/1000; last = ts; if (dt > 0.2) dt = 0.2;
  if (playing) {
    if (fin) {
      if (ts > restartAt) reset();
    } else if (ts >= pauseUntil) {
      if (needMoving) { setMoving(); needMoving = false; }
      s += V*mult*dt;
      while (nextStop < STOPS.length && s >= stopD[nextStop]) {
        s = stopD[nextStop]; arrive(nextStop); nextStop++; pauseUntil = ts + PAUSE;
        if (stopD[nextStop] === s) continue; else break;
      }
      if (s >= TOTAL && nextStop >= STOPS.length) {
        s = TOTAL; fin = true; restartAt = ts + 3500;
        statusEl.innerHTML = '✅ 모든 업체 방문 완료 · 총 이동거리 약 '+(TOTAL/1000).toFixed(1)+' km';
      }
      place(s);
    } else {
      place(s);
    }
  }
  requestAnimationFrame(frame);
}
playBtn.onclick = () => { playing = !playing; playBtn.textContent = playing ? '⏸ 일시정지' : '▶ 재생'; };
document.getElementById('restart').onclick = () => { reset(); playing = true; playBtn.textContent = '⏸ 일시정지'; };
document.getElementById('spd').onchange = e => { mult = parseFloat(e.target.value); };
reset();
requestAnimationFrame(frame);
})();
</script></body></html>
"""


# ─────────────────────────────────────────────────────────
# 사이드바
# ─────────────────────────────────────────────────────────
st.title("📊 대용량 수요처 이상 감지 대시보드")

with st.sidebar:
    st.header("📂 데이터 및 설정")

    st.subheader("1. 판매량 데이터 (요약/엑셀)")
    src_sales = st.radio("판매량 데이터 소스", ["레포 파일 사용", "엑셀 업로드(.xlsx)"], index=0, key="rpt_sales_src")
    excel_bytes = None
    if src_sales == "엑셀 업로드(.xlsx)":
        up_sales = st.file_uploader("판매량(계획_실적).xlsx 형식", type=["xlsx"], key="rpt_sales_uploader")
        if up_sales is not None: excel_bytes = up_sales.getvalue()
    else:
        try:
            path_sales = Path(__file__).parent / DEFAULT_SALES_XLSX
            if path_sales.exists(): excel_bytes = path_sales.read_bytes()
        except Exception:
            pass

    st.markdown("---")
    st.subheader("2. 업종별 데이터 (상세/CSV)")
    src_csv = st.radio("업종별 데이터 소스", ["레포 파일 사용", "CSV 업로드(.csv)"], index=0, key="csv_src")
    if src_csv == "CSV 업로드(.csv)":
        up_csvs = st.file_uploader("가정용외_*.csv 형식 (다중 업로드 가능)", type=["csv"],
                                    accept_multiple_files=True, key="csv_uploader")
        if up_csvs:
            df_list = []
            for f in up_csvs:
                df_tmp = load_safe_csv(f.getvalue())
                if not df_tmp.empty:
                    df_list.append(df_tmp)
            if df_list: st.session_state['merged_csv_df'] = pd.concat(df_list, ignore_index=True)
        else:
            if 'merged_csv_df' in st.session_state: del st.session_state['merged_csv_df']

    st.markdown("---")
    st.subheader("🗺️ 3. 지도 위경도 데이터 (CSV)")
    src_coord = st.radio("위경도 데이터 소스", ["레포 파일(깃허브) 사용", "CSV 업로드(.csv)"], index=0, key="coord_src")
    coord_df = pd.DataFrame()
    if src_coord == "CSV 업로드(.csv)":
        up_coord = st.file_uploader("위경도 매핑 파일 업로드", type=["csv"], key="coord_uploader")
        if up_coord:
            coord_df = load_safe_csv(up_coord.getvalue())
    else:
        try:
            coord_path = Path(__file__).parent / "address_with_latlon.csv"
            if coord_path.exists():
                coord_df = load_safe_csv(coord_path.read_bytes())
            else:
                res = requests.get(f"{GITHUB_RAW_BASE}/address_with_latlon.csv", timeout=5)
                if res.status_code == 200:
                    coord_df = load_safe_csv(res.content)
        except Exception:
            pass


# ─────────────────────────────────────────────────────────
# 본문
# ─────────────────────────────────────────────────────────
long_dict_rpt: Dict[str, pd.DataFrame] = {}
if excel_bytes is not None:
    sheets_rpt = load_all_sheets(excel_bytes)
    long_dict_rpt = build_long_dict(sheets_rpt)

df_csv = pd.DataFrame()
_csv_cleaned = False
if src_csv == "레포 파일 사용":
    try:
        repo_dir = Path(__file__).parent
        all_csvs = list(repo_dir.glob("*가정용외*.csv")) + list(repo_dir.glob("가정용외*.csv"))
        all_csvs = sorted(set(all_csvs))
        _sig = tuple((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in all_csvs)
        df_csv = load_repo_usage_csvs(str(repo_dir), _sig)
        _csv_cleaned = not df_csv.empty
    except Exception:
        pass

if df_csv.empty and 'merged_csv_df' in st.session_state:
    df_csv = st.session_state['merged_csv_df'].copy()

if not df_csv.empty and not _csv_cleaned:
    if "사용량(mj)" in df_csv.columns: df_csv["사용량(mj)"] = df_csv["사용량(mj)"].apply(clean_korean_finance_number)
    if "사용량(m3)" in df_csv.columns: df_csv["사용량(m3)"] = df_csv["사용량(m3)"].apply(clean_korean_finance_number)

comments_db = load_comments_db()
rpt_tabs = st.tabs(["열량 기준 (GJ)", "부피 기준 (천m³)"])

for idx, rpt_tab in enumerate(rpt_tabs):
    with rpt_tab:
        if idx == 0:
            df_long_rpt = long_dict_rpt.get("열량", pd.DataFrame())
            unit_str = "GJ"
            val_col = "사용량(mj)"
            key_sfx = "_gj"
        else:
            df_long_rpt = long_dict_rpt.get("부피", pd.DataFrame())
            unit_str = "천m³"
            val_col = "사용량(m3)"
            key_sfx = "_vol"

        st.markdown(f"#### 📅 기준 일자 설정")

        years_available = [2024, 2025, 2026]
        default_y_index = len(years_available) - 1
        default_m_index = 2
        excel_latest_ym = None   # 엑셀 실적이 있는 가장 최근 (연, 월)
        _auto_ym_msg = ""

        if not df_long_rpt.empty:
            years_available = sorted(df_long_rpt["연"].unique().tolist())
            # 대시보드 분석 대상(산업용·업무용)의 실적이 있는 가장 최근 월 기준 (없으면 전체 그룹 기준)
            actual_data = df_long_rpt[(df_long_rpt["계획/실적"] == "실적") & (df_long_rpt["값"] > 0)
                                      & (df_long_rpt["그룹"].isin(["산업용", "업무용"]))]
            if actual_data.empty:
                actual_data = df_long_rpt[(df_long_rpt["계획/실적"] == "실적") & (df_long_rpt["값"] > 0)]
            if not actual_data.empty:
                max_year = actual_data["연"].max()
                max_month_val = actual_data[actual_data["연"] == max_year]["월"].max()
                default_y_index = years_available.index(max_year) if max_year in years_available else len(years_available) - 1
                default_m_index = int(max_month_val - 1)
                excel_latest_ym = (int(max_year), int(max_month_val))

        df_csv_tab = df_csv.copy()
        if not df_csv_tab.empty:
            df_csv_tab["연_csv"] = 2026
            df_csv_tab["월_csv"] = 3

            if unit_str == "GJ" and "사용량(mj)" in df_csv_tab.columns:
                df_csv_tab["사용량(mj)"] = pd.to_numeric(df_csv_tab["사용량(mj)"], errors="coerce").fillna(0) / 1000.0
            elif unit_str == "천m³" and "사용량(m3)" in df_csv_tab.columns:
                df_csv_tab["사용량(m3)"] = pd.to_numeric(df_csv_tab["사용량(m3)"], errors="coerce").fillna(0) / 1000.0

            df_csv_tab["날짜_파싱"] = pd.to_datetime("2026-03-01")
            date_col = None
            for c in ["청구년월", "매출년월", "년월", "기준년월"]:
                if c in df_csv_tab.columns:
                    date_col = c
                    break

            if date_col:
                try:
                    parsed = pd.to_datetime(df_csv_tab[date_col], format="%b-%y", errors="coerce")
                    mask = parsed.isna()
                    if mask.any():
                        parsed.loc[mask] = pd.to_datetime(df_csv_tab.loc[mask, date_col], format="%Y%m", errors="coerce")
                    mask = parsed.isna()
                    if mask.any():
                        parsed.loc[mask] = pd.to_datetime(df_csv_tab.loc[mask, date_col], errors="coerce")
                    df_csv_tab["날짜_파싱"] = parsed.fillna(pd.to_datetime("2026-03-01"))
                except Exception:
                    pass

            df_csv_tab["연_csv"] = df_csv_tab["날짜_파싱"].dt.year
            df_csv_tab["월_csv"] = df_csv_tab["날짜_파싱"].dt.month

            # 사용량이 실제로 있는(>0) 가장 최근 월 기준 (0·빈 값으로 채워진 미래 월은 제외)
            _csv_tgt = df_csv_tab
            if "용도" in df_csv_tab.columns:   # 분석 대상(산업용·업무용) 행만 기준으로 삼음
                _m_tgt = df_csv_tab["용도"].isin(["산업용", "업무용"])
                if "상품명" in df_csv_tab.columns:
                    _m_tgt = _m_tgt | (df_csv_tab["상품명"].astype(str).str.replace(r"\s+", "", regex=True)
                                       .isin(["냉난방용(업무)", "업무난방용", "주한미군"]))
                if _m_tgt.any():
                    _csv_tgt = df_csv_tab[_m_tgt]
            _csv_pos = (_csv_tgt[pd.to_numeric(_csv_tgt[val_col], errors="coerce").fillna(0) > 0]
                        if val_col in _csv_tgt.columns else _csv_tgt)
            _csv_base = _csv_pos if not _csv_pos.empty else df_csv_tab
            _cnt = _csv_base.groupby("날짜_파싱").size()
            if not _cnt.empty:   # 월별 건수가 최대 월의 10% 미만인 달(늦게 청구된 소수 건)은 '실적 있는 달'로 보지 않음
                _cnt = _cnt[_cnt >= _cnt.max() * 0.1]
                _csv_base = _csv_base[_csv_base["날짜_파싱"].isin(_cnt.index)]
            csv_max_date = _csv_base["날짜_파싱"].max()
            if pd.notna(csv_max_date):
                _ym = (int(csv_max_date.year), int(csv_max_date.month))
                if excel_latest_ym is not None:   # 엑셀 실적이 더 이전 월까지만 있으면 그 월을 기본값으로
                    _ym = min(_ym, excel_latest_ym)
                if _ym[0] in years_available:
                    default_y_index = years_available.index(_ym[0])
                default_m_index = int(_ym[1] - 1)
                _auto_ym_msg = (f"자동 선택 기준: CSV 실적 최신 {int(csv_max_date.year)}-{int(csv_max_date.month):02d}"
                                + (f" / 엑셀 실적 최신 {excel_latest_ym[0]}-{excel_latest_ym[1]:02d}" if excel_latest_ym else " / 엑셀 실적 없음"))

        c_y, c_m, c_agg, c_empty = st.columns([1, 1, 2, 1])
        with c_y:
            sel_year_rpt = st.selectbox("기준 연도", years_available, index=default_y_index, key=f"rpt_yr{key_sfx}")
        with c_m:
            sel_month_str = st.selectbox("기준 월", [f"{m}월" for m in range(1, 13)], index=default_m_index, key=f"rpt_mo{key_sfx}")
        with c_agg:
            agg_mode = st.radio("집계 기준", ["당월 실적", "누적 실적 (1월~당월)"], index=0, horizontal=True, key=f"agg_mode_{key_sfx}")

        if _auto_ym_msg:
            st.caption(_auto_ym_msg)
        max_month = int(sel_month_str.replace("월", ""))
        report_db_key = f"{sel_year_rpt}_{max_month}M_{unit_str}_yoy_only"
        if report_db_key not in comments_db: comments_db[report_db_key] = {}

        st.markdown("<hr style='margin: 10px 0 30px 0;'>", unsafe_allow_html=True)

        # ─────────────────────────────────────────────────────────
        # 1. 지도
        # ─────────────────────────────────────────────────────────
        st.markdown(
            f"### 🗺️ 1. 대용량 수요처 이상 감지 모니터링 지도 "
            f"<span style='float:right; font-size:13px; font-weight:normal; color:gray;'>(단위: {unit_str})</span>",
            unsafe_allow_html=True
        )
        st.caption("※ YoY 기준 5% 이상 사용량이 하락한 업체를 지도에 마커로 표시하여 현장 방문을 유도합니다.")
        st.markdown("""
        <div style='background-color: #f1f3f5; padding: 12px; border-radius: 6px; margin-bottom: 15px; font-size: 14px;'>
            <b>💡 지도 마커(알람) 3단계 구분 안내</b><br>
            • <b>심각 (20% 이상 하락)</b> : 가장 크고 진한 색상의 마커<br>
            • <b>경계 (10% 이상 하락)</b> : 중간 크기와 중간 농도의 마커<br>
            • <b>주의 (5% 이상 하락)</b> : 작고 연한 색상의 마커<br>
            <span style='font-size: 12px; color: #555;'>※ 산업용은 붉은색(🔴), 업무용은 푸른색(🔵) 계열로 표시됩니다.</span>
        </div>
        """, unsafe_allow_html=True)

        map_c1, map_c2, map_c3 = st.columns([1, 1, 1])
        with map_c1:
            map_usage = st.radio("📍 지도에 표시할 용도 선택", ["산업용", "업무용"], index=0, horizontal=True, key=f"map_radio_{key_sfx}")
        with map_c2:
            comp_mode = st.radio("📍 비교 기준", ["YoY", "전월대비"], index=0, horizontal=True, key=f"comp_mode_{key_sfx}")
        with map_c3:
            map_style_ui = st.radio("📍 지도 배경 테마", ["다크 모드 (기본)", "일반 도로 지도"], index=0, horizontal=True, key=f"map_style_{key_sfx}")

        # ✅ Carto 스타일 (Mapbox 토큰 불필요)
        deck_map_style = (
            "https://basemaps.cartocdn.com/gl/dark-matter-gl-style/style.json"
            if map_style_ui == "다크 모드 (기본)"
            else "https://basemaps.cartocdn.com/gl/positron-gl-style/style.json"
        )

        curr_year = sel_year_rpt
        curr_month = max_month
        if comp_mode == "YoY":
            prev_year = curr_year - 1
            prev_month = curr_month
        else:
            prev_year = curr_year if curr_month > 1 else curr_year - 1
            prev_month = curr_month - 1 if curr_month > 1 else 12

        def get_mask(df, y, m, agg):
            if agg == "누적 실적 (1월~당월)":
                return (df["연_csv"] == y) & (df["월_csv"] <= m)
            else:
                return (df["연_csv"] == y) & (df["월_csv"] == m)

        if (not df_csv_tab.empty and "도로명주소" in df_csv_tab.columns
                and "고객명" in df_csv_tab.columns
                and val_col in df_csv_tab.columns
                and "용도" in df_csv_tab.columns):

            if map_usage == "산업용":
                df_map_filtered = df_csv_tab[df_csv_tab["용도"] == "산업용"].copy()
            else:
                if "상품명" in df_csv_tab.columns:
                    prod_s = df_csv_tab["상품명"].astype(str).str.replace(r"\s+", "", regex=True)
                    mask_u = (df_csv_tab["용도"] == "업무용") | (prod_s.isin(["냉난방용(업무)", "업무난방용", "주한미군"]))
                    df_map_filtered = df_csv_tab[mask_u].copy()
                else:
                    df_map_filtered = df_csv_tab[df_csv_tab["용도"] == "업무용"].copy()

            df_map_filtered["용도_태그"] = f"[{map_usage}]"
            mask_curr_map = get_mask(df_map_filtered, curr_year, curr_month, agg_mode)
            mask_prev_map = get_mask(df_map_filtered, prev_year, prev_month, agg_mode)

            map_curr = (df_map_filtered[mask_curr_map]
                        .groupby(["고객명", "도로명주소", "용도_태그"], as_index=False)[val_col]
                        .sum().rename(columns={val_col: "당해년도"}))
            map_prev = (df_map_filtered[mask_prev_map]
                        .groupby(["고객명", "도로명주소", "용도_태그"], as_index=False)[val_col]
                        .sum().rename(columns={val_col: "전년도"}))

            if not map_curr.empty and not map_prev.empty:
                df_map_merged = pd.merge(map_curr, map_prev, on=["고객명", "도로명주소", "용도_태그"], how="inner").fillna(0)
                df_map_merged["증감률(%)"] = np.where(
                    df_map_merged["전년도"] > 0,
                    ((df_map_merged["당해년도"] - df_map_merged["전년도"]) / df_map_merged["전년도"]) * 100,
                    0
                )
                alarm_df = df_map_merged[df_map_merged["증감률(%)"] <= -5].copy()

                if alarm_df.empty:
                    st.success(f"✅ 선택한 기간 내 5% 이상 하락한 {map_usage} 리스크 업체가 없습니다.")
                else:
                    st.warning(f"🚨 총 **{len(alarm_df)}**개의 {map_usage} 업체에서 5% 이상 하락 신호가 감지되었습니다.")

                    alarm_df["감소량"] = alarm_df["전년도"] - alarm_df["당해년도"]
                    alarm_df = alarm_df.sort_values(by="감소량", ascending=False).head(100).reset_index(drop=True)
                    alarm_df["증감"] = alarm_df["당해년도"] - alarm_df["전년도"]

                    lats, lons, tooltips, colors, radiuses = [], [], [], [], []
                    for _, row in alarm_df.iterrows():
                        lat, lon = get_coord_from_df(row['도로명주소'], coord_df)
                        lats.append(lat)
                        lons.append(lon)
                        rate = row['증감률(%)']
                        if map_usage == "산업용":
                            if rate <= -20:   level, c_color, r_size = "심각", [180, 0, 0, 255], 150
                            elif rate <= -10: level, c_color, r_size = "경계", [255, 80, 80, 200], 100
                            else:             level, c_color, r_size = "주의", [255, 150, 150, 200], 80
                        else:
                            if rate <= -20:   level, c_color, r_size = "심각", [0, 0, 180, 255], 150
                            elif rate <= -10: level, c_color, r_size = "경계", [80, 150, 255, 200], 100
                            else:             level, c_color, r_size = "주의", [120, 180, 255, 200], 80
                        colors.append(c_color)
                        radiuses.append(r_size)
                        info = f"<b>{row['용도_태그']} {row['고객명']} <span style='color:red;'>[{level}]</span></b><br/>"
                        info += f"전년/전월: {row['전년도']:,.0f} / 당해: {row['당해년도']:,.0f}<br/>"
                        info += f"증감률: <span style='color:red; font-weight:bold;'>{row['증감률(%)']:.1f}%</span><br/>"
                        info += f"<span style='font-size:0.8em; color:gray;'>{row['도로명주소']}</span>"
                        tooltips.append(info)

                    alarm_df['lat'] = lats
                    alarm_df['lon'] = lons
                    alarm_df['tooltip'] = tooltips
                    alarm_df['color'] = colors
                    alarm_df['radius'] = radiuses
                    alarm_df = alarm_df.dropna(subset=['lat', 'lon'])

                    if not alarm_df.empty:
                        editor_key = f"editor_{map_usage}_{key_sfx}"
                        selected_indices = []
                        if editor_key in st.session_state:
                            edited_rows = st.session_state[editor_key].get("edited_rows", {})
                            for idx_str, row_changes in edited_rows.items():
                                if row_changes.get("선택", False):
                                    idx_int = int(idx_str)
                                    if idx_int < len(alarm_df):
                                        selected_indices.append(idx_int)

                        map_df = alarm_df.iloc[selected_indices].copy() if selected_indices else alarm_df.copy()

                        layer = pdk.Layer(
                            "ScatterplotLayer", data=map_df,
                            get_position='[lon, lat]', get_color='color', get_radius='radius',
                            pickable=True, opacity=0.6, filled=True, stroked=True,
                            get_line_color=[255, 255, 255, 200], line_width_min_pixels=1, radius_max_pixels=40
                        )
                        layers = [layer]
                        start_lat, start_lon = 35.8660194, 128.5332943
                        route_anim = None   # 동선 그리기 결과(방문 순서·경로) 보관

                        if selected_indices:
                            # ✅ use_container_width=True (1.63.0에서 유효한 파라미터)
                            draw_route = st.button(
                                "🚗 선택 업체 최적 동선(실제 도로) 그리기",
                                width="stretch",
                                key=f"draw_route_btn_{key_sfx}"
                            )
                            start_pt_data = pd.DataFrame([{
                                "lon": start_lon, "lat": start_lat,
                                "tooltip": "<b>🏢 대성에너지 서부지사 (출발지)</b>",
                                "color": [255, 193, 7, 255], "radius": 150
                            }])
                            layers.append(pdk.Layer(
                                "ScatterplotLayer", data=start_pt_data,
                                get_position='[lon, lat]', get_color='color', get_radius='radius',
                                pickable=True, opacity=1.0, filled=True, stroked=True,
                                get_line_color=[0, 0, 0, 255], line_width_min_pixels=2, radius_max_pixels=15
                            ))
                            if draw_route:
                                with st.spinner("카카오 모빌리티 API를 통해 최적 도로 경로를 탐색 중입니다..."):
                                    unvisited = map_df[['lon', 'lat', '고객명', '증감률(%)', '도로명주소']].to_dict('records')
                                    curr_lat_r, curr_lon_r = start_lat, start_lon
                                    ordered_stops = []
                                    while unvisited:
                                        nearest = min(unvisited, key=lambda pt: (pt['lat'] - curr_lat_r) ** 2 + (pt['lon'] - curr_lon_r) ** 2)
                                        ordered_stops.append(nearest)
                                        curr_lat_r, curr_lon_r = nearest['lat'], nearest['lon']
                                        unvisited.remove(nearest)
                                    full_route_coords = []
                                    stop_end_idx = []
                                    current_pt = [start_lon, start_lat]
                                    for stop in ordered_stops:
                                        target_pt = [stop['lon'], stop['lat']]
                                        route_segment = get_kakao_route(current_pt[0], current_pt[1], target_pt[0], target_pt[1])
                                        full_route_coords.extend(route_segment if route_segment else [current_pt, target_pt])
                                        stop_end_idx.append(len(full_route_coords) - 1)
                                        current_pt = target_pt
                                    if full_route_coords:
                                        path_data = pd.DataFrame([{"path": full_route_coords, "color": [46, 204, 113, 255]}])
                                        layers.append(pdk.Layer(
                                            "PathLayer", data=path_data,
                                            get_path="path", get_color="color",
                                            width_scale=20, width_min_pixels=3, get_width=5
                                        ))
                                        route_anim = {"stops": ordered_stops, "route": full_route_coords, "idx": stop_end_idx}
                                        st.success("✨ 최적 도로 경로가 지도에 표시되었습니다!")

                        view_state = pdk.ViewState(
                            latitude=start_lat if selected_indices else alarm_df['lat'].mean(),
                            longitude=start_lon if selected_indices else alarm_df['lon'].mean(),
                            zoom=11, pitch=40,
                        )
                        deck_obj = pdk.Deck(
                            map_style=deck_map_style,
                            layers=layers,
                            initial_view_state=view_state,
                            tooltip={"html": "{tooltip}", "style": {"backgroundColor": "white", "color": "black"}}
                        )
                        if route_anim is not None:
                            try:
                                st.components.v1.html(
                                    build_route_html(start_lat, start_lon, route_anim["stops"], route_anim["route"],
                                                     route_anim["idx"], dark=(map_style_ui == "다크 모드 (기본)")),
                                    height=660
                                )
                                st.markdown("**🚩 방문 순서** (🏢 대성에너지 서부지사 출발 → 가까운 업체부터 차례로 방문)")
                                _order_md = "| 순서 | 고객명 | 증감률 | 도로명주소 |\n|:--:|:--|--:|:--|\n"
                                _order_md += "| 🏢 출발 | 대성에너지 서부지사 | - | - |\n"
                                for _n, _s in enumerate(route_anim["stops"], start=1):
                                    _order_md += (f"| {_n} | {str(_s['고객명']).replace('|', '/')} | {_s['증감률(%)']:.1f}% | "
                                                  f"{str(_s['도로명주소']).replace('|', '/')} |\n")
                                st.markdown(_order_md)
                            except Exception as _route_err:   # 애니메이션 지도 실패 시 기존 지도로 대체
                                st.warning(f"동선 애니메이션을 표시하지 못해 기본 지도로 대체합니다. ({type(_route_err).__name__}: {_route_err})")
                                st.pydeck_chart(deck_obj)
                        else:
                            st.pydeck_chart(deck_obj)

                        st.markdown(
                            f"<br><b>📋 지도 표기 업체 요약표</b> "
                            f"<span style='font-size:13px; color:#d32f2f; margin-left:10px;'>✅ 표 좌측 [선택] 체크 시 상단 지도에 선택 업체와 출발지가 뜹니다.</span>",
                            unsafe_allow_html=True
                        )
                        prev_col_name = "전년도" if comp_mode == "YoY" else "전월"
                        curr_col_name = "당해년도" if comp_mode == "YoY" else "당월"
                        show_cols = ['용도_태그', '고객명', '도로명주소', '전년도', '당해년도', '증감', '증감률(%)']
                        df_show = alarm_df[show_cols].copy()
                        df_show = df_show.rename(columns={"전년도": prev_col_name, "당해년도": curr_col_name})
                        df_show.insert(0, "No.", range(1, len(df_show) + 1))
                        df_show.insert(0, "선택", False)
                        df_show["비고"] = np.where(df_show["증감률(%)"] <= -99.9, "폐업의심", "")

                        sum_prev_all = df_show[prev_col_name].sum()
                        sum_curr_all = df_show[curr_col_name].sum()
                        sum_rate_all = ((sum_curr_all - sum_prev_all) / sum_prev_all * 100) if sum_prev_all > 0 else 0
                        total_row = pd.DataFrame([{
                            "선택": False, "No.": "", "용도_태그": "💡 총계",
                            "고객명": "", "도로명주소": "",
                            prev_col_name: sum_prev_all, curr_col_name: sum_curr_all,
                            "증감": sum_curr_all - sum_prev_all,
                            "증감률(%)": sum_rate_all, "비고": ""
                        }])
                        df_show = pd.concat([df_show, total_row], ignore_index=True)

                        # ✅ st.data_editor에 순수 DataFrame만 전달 (Styler 절대 사용 안 함)
                        st.data_editor(
                            df_show,
                            column_config={
                                "선택": st.column_config.CheckboxColumn("선택", default=False),
                                prev_col_name: st.column_config.NumberColumn(format="%.0f"),
                                curr_col_name: st.column_config.NumberColumn(format="%.0f"),
                                "증감": st.column_config.NumberColumn(format="%.0f"),
                                "증감률(%)": st.column_config.NumberColumn(format="%.1f"),
                            },
                            disabled=[c for c in df_show.columns if c != "선택"],
                            hide_index=True,
                            width="stretch",
                            key=editor_key,
                        )
                    else:
                        st.error("매핑된 위경도 좌표가 없어 지도를 표시할 수 없습니다.")
            else:
                st.info("비교할 과거 또는 당해 연도 데이터가 없습니다.")
        else:
            st.info("데이터에 '도로명주소', '고객명', '용도' 컬럼이 없거나 데이터가 부족합니다.")

        st.markdown("<hr style='border-top: 2px solid #1e3a8a; margin: 50px 0 20px 0;'>", unsafe_allow_html=True)

        # ─────────────────────────────────────────────────────────
        # 분석 함수
        # ─────────────────────────────────────────────────────────
        def render_full_usage_report(usage_name, section_num, key_sfx_inner, db_key):
            df_u_csv = pd.DataFrame()

            st.markdown(f"#### 📈 {section_num}. 용도별 판매량 분석 : {usage_name}")

            if not df_long_rpt.empty:
                df_u = df_long_rpt[(df_long_rpt["그룹"] == usage_name)]
                p_curr_act_all = df_u[(df_u["연"] == curr_year) & (df_u["계획/실적"] == "실적")].groupby("월")["값"].sum()
                p_prev_act_all = df_u[(df_u["연"] == prev_year) & (df_u["계획/실적"] == "실적")].groupby("월")["값"].sum()
            else:
                if not df_csv_tab.empty and val_col in df_csv_tab.columns:
                    if "상품명" in df_csv_tab.columns:
                        csv_products = df_csv_tab["상품명"].astype(str).str.replace(r"\s+", "", regex=True)
                    else:
                        csv_products = pd.Series([""] * len(df_csv_tab), index=df_csv_tab.index)
                    if usage_name == "산업용":
                        df_u_csv = df_csv_tab[csv_products == "산업용"].copy()
                    else:
                        valid_biz = ["냉난방용(업무)", "업무난방용", "주한미군"]
                        df_u_csv = df_csv_tab[csv_products.isin(valid_biz)].copy()
                    p_curr_act_all = df_u_csv[df_u_csv["연_csv"] == curr_year].groupby("월_csv")[val_col].sum()
                    p_prev_act_all = df_u_csv[df_u_csv["연_csv"] == prev_year].groupby("월_csv")[val_col].sum()
                else:
                    p_curr_act_all = pd.Series(dtype=float)
                    p_prev_act_all = pd.Series(dtype=float)

            months_list = list(range(1, curr_month + 1))

            if comp_mode == "YoY":
                if agg_mode == "누적 실적 (1월~당월)":
                    sum_act = p_curr_act_all[p_curr_act_all.index <= curr_month].sum()
                    sum_prev = p_prev_act_all[p_prev_act_all.index <= prev_month].sum()
                    top_title = f"**■ 누적 실적 비교 ({curr_month}월 누적)**"
                else:
                    sum_act = p_curr_act_all.get(curr_month, 0)
                    sum_prev = p_prev_act_all.get(prev_month, 0)
                    top_title = f"**■ 당월 실적 비교 ({curr_month}월 당월)**"
                prev_name = f"{prev_year}년"
                curr_name = f"{curr_year}년"
                diff_label = "전년대비"
                vals_prev = [p_prev_act_all.get(m, 0) for m in months_list]
                prev_legend = f"{prev_year}년 실적"
            else:
                if agg_mode == "누적 실적 (1월~당월)":
                    sum_act = p_curr_act_all[p_curr_act_all.index <= curr_month].sum()
                    sum_prev = p_prev_act_all[p_prev_act_all.index <= prev_month].sum()
                    top_title = f"**■ 누적 ({prev_month}월 vs {curr_month}월)**"
                else:
                    sum_act = p_curr_act_all.get(curr_month, 0)
                    sum_prev = p_prev_act_all.get(prev_month, 0)
                    top_title = f"**■ 전월 실적 비교 ({prev_month}월 vs {curr_month}월)**"
                prev_name = f"전월({prev_month}월)"
                curr_name = f"당월({curr_month}월)"
                diff_label = "전월대비"
                vals_prev = []
                for m in months_list:
                    if m > 1:
                        vals_prev.append(p_curr_act_all.get(m - 1, 0))
                    else:
                        if not df_long_rpt.empty:
                            p_last_yr = df_long_rpt[
                                (df_long_rpt["그룹"] == usage_name) &
                                (df_long_rpt["연"] == curr_year - 1) &
                                (df_long_rpt["계획/실적"] == "실적")
                            ].groupby("월")["값"].sum()
                            vals_prev.append(p_last_yr.get(12, 0))
                        elif not df_u_csv.empty:
                            p_last_yr = df_u_csv[df_u_csv["연_csv"] == curr_year - 1].groupby("월_csv")[val_col].sum()
                            vals_prev.append(p_last_yr.get(12, 0))
                        else:
                            vals_prev.append(0)
                prev_legend = "전월 실적"

            diff_prev = sum_act - sum_prev
            rate_prev = (sum_act / sum_prev * 100) if sum_prev > 0 else 0
            sign_prev = "+" if diff_prev > 0 else ""
            curr_legend = f"{curr_year}년 실적" if comp_mode == "YoY" else "당월 실적"
            desc_status = "감소" if diff_prev < 0 else "증가"

            st.markdown(
                f"""<div style="background-color: #f8f9fa; border-left: 5px solid #1e3a8a; padding: 15px;
                    margin-bottom: 20px; border-radius: 4px;">
                    <div style="font-size: 15px; color: #1e3a8a; font-weight: 700; line-height: 1.6;">
                        💡 [요약] 당해 실적: {sum_act:,.0f} {unit_str}<br>
                        {diff_label} <span style="color: {'#d32f2f' if diff_prev < 0 else '#1f77b4'};">
                        {abs(diff_prev):,.0f} {unit_str} {desc_status} ({sign_prev}{rate_prev:.1f}%)</span>
                    </div></div>""",
                unsafe_allow_html=True
            )

            vals_act = [p_curr_act_all.get(m, 0) for m in months_list]
            overall_max = max(max(vals_act) if vals_act else 0, max(vals_prev) if vals_prev else 0,
                              sum_prev, sum_act)
            yaxis_range = [0, overall_max * 1.1 if overall_max > 0 else 100]
            # 좌측(누적/당월 비교)·우측(월별 추이) 차트가 각자 자기 값에 맞는 눈금을 쓰도록 분리
            _max_c = max(sum_prev, sum_act)
            _max_m = max(max(vals_act) if vals_act else 0, max(vals_prev) if vals_prev else 0)
            yaxis_range_c = [0, _max_c * 1.1 if _max_c > 0 else 100]
            yaxis_range_m = [0, _max_m * 1.1 if _max_m > 0 else 100]

            col_c, col_m = st.columns([1, 2.5])
            with col_c:
                st.markdown(top_title, unsafe_allow_html=True)
                fig_c = go.Figure()
                fig_c.update_layout(margin=dict(t=30, b=20, l=40, r=10), height=420, showlegend=False)
                fig_c.update_yaxes(range=yaxis_range_c)
                fig_c.add_trace(go.Bar(
                    x=[f"{prev_name}<br>실적", f"{curr_name}<br>실적"], y=[sum_prev, sum_act],
                    marker_color=[COLOR_PREV, COLOR_ACT],
                    text=[f"{sum_prev:,.0f}", f"{sum_act:,.0f}"],
                    textposition='auto', textfont=dict(size=14)
                ))
                # ✅ use_container_width=True (1.63.0 정상 파라미터)
                st.plotly_chart(fig_c, key=f"fig_c_{usage_name}_{key_sfx_inner}", width="stretch")

            with col_m:
                st.markdown(f"**■ 월별 실적 추이**", unsafe_allow_html=True)
                fig_m = go.Figure()
                fig_m.update_layout(
                    barmode='group', xaxis=dict(tickmode='linear', tick0=1, dtick=1),
                    margin=dict(t=30, b=20, l=40, r=10), height=420,
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                )
                fig_m.update_yaxes(range=yaxis_range_m)
                fig_m.add_trace(go.Bar(x=months_list, y=vals_prev, name=prev_legend, marker_color=COLOR_PREV,
                    text=[f"{v:,.0f}" if v > 0 else "" for v in vals_prev], textposition='auto', textfont=dict(size=11)))
                fig_m.add_trace(go.Bar(x=months_list, y=vals_act, name=curr_legend, marker_color=COLOR_ACT,
                    text=[f"{v:,.0f}" if v > 0 else "" for v in vals_act], textposition='auto', textfont=dict(size=11)))
                # ✅ use_container_width=True
                st.plotly_chart(fig_m, key=f"fig_m_{usage_name}_{key_sfx_inner}", width="stretch")

            if not df_csv_tab.empty and val_col in df_csv_tab.columns:
                if "상품명" in df_csv_tab.columns:
                    csv_products2 = df_csv_tab["상품명"].astype(str).str.replace(r"\s+", "", regex=True)
                else:
                    csv_products2 = pd.Series([""] * len(df_csv_tab), index=df_csv_tab.index)

                if usage_name == "산업용":
                    df_sub = df_csv_tab[csv_products2 == "산업용"].copy()
                    grp_col = "업종"
                else:
                    valid_biz = ["냉난방용(업무)", "업무난방용", "주한미군"]
                    df_sub = df_csv_tab[csv_products2.isin(valid_biz)].copy()
                    if "업종분류" in df_sub.columns:
                        df_sub["업종"] = df_sub["업종분류"]
                    grp_col = "업종"

                mask_curr_sub = get_mask(df_sub, curr_year, curr_month, agg_mode)
                mask_prev_sub = get_mask(df_sub, prev_year, prev_month, agg_mode)

                if not df_sub.empty and grp_col in df_sub.columns:
                    curr_ind = (df_sub[mask_curr_sub].groupby(grp_col, as_index=False)[val_col]
                                .sum().rename(columns={val_col: curr_name}))
                    prev_ind = (df_sub[mask_prev_sub].groupby(grp_col, as_index=False)[val_col]
                                .sum().rename(columns={val_col: prev_name}))
                    ind_comp = pd.merge(prev_ind, curr_ind, on=grp_col, how="outer").fillna(0)
                    ind_comp = ind_comp.sort_values(curr_name, ascending=False).reset_index(drop=True)

                    if len(ind_comp) > 10:
                        top10 = ind_comp.iloc[:10].copy()
                        others = ind_comp.iloc[10:].copy()
                        others_row = pd.DataFrame([{grp_col: "기타", prev_name: others[prev_name].sum(), curr_name: others[curr_name].sum()}])
                        ind_comp_plot = pd.concat([top10, others_row], ignore_index=True)
                    else:
                        ind_comp_plot = ind_comp.copy()

                    ind_comp_plot["증감절대값"] = abs(ind_comp_plot[curr_name] - ind_comp_plot[prev_name])
                    max_diff_idx = ind_comp_plot["증감절대값"].idxmax()
                    colors_act = [COLOR_ACT] * len(ind_comp_plot)
                    if pd.notna(max_diff_idx): colors_act[int(max_diff_idx)] = "#d32f2f"

                    st.markdown(f"**■ 세부 업종별 판매량 비교**")
                    fig_ind = go.Figure()
                    fig_ind.add_trace(go.Bar(x=ind_comp_plot[grp_col], y=ind_comp_plot[prev_name], name=prev_name,
                        marker_color=COLOR_PREV, text=[f"{v:,.0f}" if v > 0 else "" for v in ind_comp_plot[prev_name]],
                        textposition='auto', textfont=dict(size=11)))
                    fig_ind.add_trace(go.Bar(x=ind_comp_plot[grp_col], y=ind_comp_plot[curr_name], name=curr_name,
                        marker_color=colors_act, text=[f"{v:,.0f}" if v > 0 else "" for v in ind_comp_plot[curr_name]],
                        textposition='auto', textfont=dict(size=11)))
                    fig_ind.update_layout(barmode='group', margin=dict(t=10, b=10, l=10, r=10), height=420,
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
                    # ✅ use_container_width=True
                    st.plotly_chart(fig_ind, key=f"fig_ind_{usage_name}_{key_sfx_inner}", width="stretch")

                st.markdown("<hr style='border-top: 1px dashed #ccc; margin: 30px 0;'>", unsafe_allow_html=True)
                st.markdown(f"**🔍 {usage_name} 개별 고객 상세 차트**")

                if not df_sub.empty and "고객명" in df_sub.columns and grp_col in df_sub.columns:
                    c_curr_all = (df_sub[mask_curr_sub].groupby(["고객명", grp_col], as_index=False)[val_col]
                                  .sum().rename(columns={val_col: curr_name}))
                    c_prev_all = (df_sub[mask_prev_sub].groupby(["고객명", grp_col], as_index=False)[val_col]
                                  .sum().rename(columns={val_col: prev_name}))
                    grp_top = pd.merge(c_prev_all, c_curr_all, on=["고객명", grp_col], how="outer").fillna(0)
                    grp_top = grp_top.sort_values(curr_name, ascending=False).reset_index(drop=True)
                    grp_top = grp_top[(grp_top[curr_name] > 0) | (grp_top[prev_name] > 0)].reset_index(drop=True)

                    top_customers = [c for c in grp_top["고객명"] if "💡" not in str(c)]
                    sel_cust = st.selectbox(
                        f"상세 분석할 고객명을 선택하세요 ({usage_name})",
                        ["선택 안함"] + top_customers,
                        key=f"sel_cust_{usage_name}_{key_sfx_inner}"
                    )

                    if sel_cust != "선택 안함":
                        c_data = df_csv_tab[df_csv_tab["고객명"] == sel_cust]
                        mask_c_curr = get_mask(c_data, curr_year, curr_month, agg_mode)
                        mask_c_prev = get_mask(c_data, prev_year, prev_month, agg_mode)
                        sum_cur_c = c_data[mask_c_curr][val_col].sum()
                        sum_prev_c = c_data[mask_c_prev][val_col].sum()
                        chart_title = (f"'{sel_cust}' 누적 사용량 ({curr_month}월 누적)"
                                       if agg_mode == "누적 실적 (1월~당월)"
                                       else f"'{sel_cust}' 당월 사용량 ({curr_month}월)")
                        diff_val = sum_cur_c - sum_prev_c
                        rate_val = (sum_cur_c / sum_prev_c * 100) if sum_prev_c > 0 else 0
                        sign_str = "+" if diff_val > 0 else ""
                        yoy_text = f"{diff_label} 증감: {sign_str}{diff_val:,.0f} ({rate_val:.1f}%)"

                        cc1, cc2 = st.columns([1, 2])
                        with cc1:
                            fig_cust_cum = go.Figure()
                            fig_cust_cum.update_layout(title=chart_title, margin=dict(t=50, b=20, l=40, r=10), height=350)
                            fig_cust_cum.add_trace(go.Bar(
                                x=[prev_name, curr_name], y=[sum_prev_c, sum_cur_c],
                                marker_color=[COLOR_PREV, COLOR_ACT],
                                text=[f"{sum_prev_c:,.0f}", f"{sum_cur_c:,.0f}"],
                                textposition='auto'
                            ))
                            fig_cust_cum.add_annotation(
                                x=0.5, y=1.05, xref="paper", yref="paper",
                                text=f"<b>{yoy_text}</b>", showarrow=False,
                                font=dict(size=13, color="#d32f2f" if diff_val < 0 else "#1f77b4"),
                                bgcolor="#f8f9fa", bordercolor="#d0d7e5", borderwidth=1, borderpad=4
                            )
                            # ✅ use_container_width=True
                            st.plotly_chart(fig_cust_cum, key=f"fig_cum_{usage_name}_{key_sfx_inner}_{sel_cust}", width="stretch")

                        with cc2:
                            fig_cust_mon = go.Figure()
                            fig_cust_mon.update_layout(
                                title=f"'{sel_cust}' 월별 사용량 추이", barmode='group',
                                xaxis=dict(tickmode='linear', tick0=1, dtick=1),
                                margin=dict(t=50, b=20, l=40, r=10), height=350,
                                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                            )
                            cur_vals_c = [c_data[(c_data['연_csv'] == curr_year) & (c_data['월_csv'] == m)][val_col].sum() for m in months_list]
                            if comp_mode == "YoY":
                                prev_vals_c = [c_data[(c_data['연_csv'] == prev_year) & (c_data['월_csv'] == m)][val_col].sum() for m in months_list]
                            else:
                                prev_vals_c = []
                                for m in months_list:
                                    if m > 1:
                                        prev_vals_c.append(c_data[(c_data['연_csv'] == curr_year) & (c_data['월_csv'] == m - 1)][val_col].sum())
                                    else:
                                        prev_vals_c.append(c_data[(c_data['연_csv'] == curr_year - 1) & (c_data['월_csv'] == 12)][val_col].sum())
                            fig_cust_mon.add_trace(go.Bar(x=months_list, y=prev_vals_c, name=prev_legend,
                                marker_color=COLOR_PREV, text=[f"{v:,.0f}" if v > 0 else "" for v in prev_vals_c],
                                textposition='auto', textfont=dict(size=11)))
                            fig_cust_mon.add_trace(go.Bar(x=months_list, y=cur_vals_c, name=curr_legend,
                                marker_color=COLOR_ACT, text=[f"{v:,.0f}" if v > 0 else "" for v in cur_vals_c],
                                textposition='auto', textfont=dict(size=11)))
                            # ✅ use_container_width=True
                            st.plotly_chart(fig_cust_mon, key=f"fig_mon_{usage_name}_{key_sfx_inner}_{sel_cust}", width="stretch")

        render_full_usage_report("산업용", "2", key_sfx, "ind")
        st.markdown("<hr style='margin: 50px 0; border-top: 2px solid #ccc;'>", unsafe_allow_html=True)
        render_full_usage_report("업무용", "3", key_sfx, "biz")

        # ─────────────────────────────────────────────────────────
        # 보고서 출력
        # ─────────────────────────────────────────────────────────
        st.markdown("<hr style='border-top: 2px solid #bbb; margin: 40px 0 20px 0;'>", unsafe_allow_html=True)
        st.markdown("### 🖨️ 4. 보고서 출력")
        st.markdown("""
            <style>
            @media print {
                header[data-testid="stHeader"] { display: none !important; }
                section[data-testid="stSidebar"] { display: none !important; }
                div[data-testid="stToolbar"] { display: none !important; }
            }
            </style>
        """, unsafe_allow_html=True)
        st.html("""
            <button onclick="window.parent.print()"
                style="padding: 12px 20px; font-size: 16px; border-radius: 8px;
                       background-color: #1e3a8a; color: white; border: none; cursor: pointer;
                       width: 100%; font-weight: bold; margin: 2px;">
                🖨️ 현재 화면 전체를 PDF로 다운로드 (인쇄)
            </button>
        """)
