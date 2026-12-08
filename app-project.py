import base64
import hashlib
import html
import io
import json
import math
import os
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st

pd.set_option("styler.render.max_elements", 2_000_000)

CACHE_FILE_PATH = "busan_kakao_vworld_coords_cache.json"
SAMPLE_FILE_NAME = "Project Data.xlsx"


def _resolve_sample_file_path() -> str:
    if "__file__" in globals():
        base_dir = os.path.dirname(os.path.abspath(__file__))
        candidate = os.path.join(base_dir, SAMPLE_FILE_NAME)
        if os.path.exists(candidate):
            return candidate
    return SAMPLE_FILE_NAME

KAKAO_ADDRESS_URL = "https://dapi.kakao.com/v2/local/search/address.json"
KAKAO_KEYWORD_URL = "https://dapi.kakao.com/v2/local/search/keyword.json"
KAKAO_CATEGORY_URL = "https://dapi.kakao.com/v2/local/search/category.json"

VWORLD_GEOCODE_URL = "https://api.vworld.kr/req/address?"
VWORLD_SEARCH_URL = "https://api.vworld.kr/req/search"
OVERPASS_URLS = [
    "https://overpass-api.de/api/interpreter",
    "https://lz4.overpass-api.de/api/interpreter",
]

LIGHT_LINE_COLORS = [
    "#2563EB", "#0EA5E9", "#10B981", "#F59E0B", "#EF4444",
    "#8B5CF6", "#EC4899", "#14B8A6", "#F97316", "#6366F1",
    "#0284C7", "#059669", "#D97706", "#DC2626", "#7C3AED",
    "#DB2777", "#0D9488", "#EA580C", "#4F46E5", "#334155",
]

DARK_LINE_COLORS = [
    "#00E5FF", "#38BDF8", "#34D399", "#FACC15", "#FB7185",
    "#A78BFA", "#F472B6", "#2DD4BF", "#FB923C", "#818CF8",
    "#60A5FA", "#4ADE80", "#FBBF24", "#F87171", "#C084FC",
    "#E879F9", "#22D3EE", "#FDBA74", "#93C5FD", "#CBD5E1",
]

LIGHT_INFRA_CATEGORIES: Dict[str, Dict] = {
    "역": {"color": "#0F172A", "size": 15, "show_label": True},
    "초·중·고·대학교": {"color": "#059669", "size": 14, "show_label": True},
    "병원": {"color": "#DC2626", "size": 12, "show_label": False},
    "은행": {"color": "#D97706", "size": 12, "show_label": False},
    "편의점": {"color": "#7C3AED", "size": 11, "show_label": False},
    "버스정류장": {"color": "#0284C7", "size": 11, "show_label": False},
}

DARK_INFRA_CATEGORIES: Dict[str, Dict] = {
    "역": {"color": "#FACC15", "size": 15, "show_label": True},
    "초·중·고·대학교": {"color": "#10B981", "size": 14, "show_label": True},
    "병원": {"color": "#F43F5E", "size": 12, "show_label": False},
    "은행": {"color": "#FB923C", "size": 12, "show_label": False},
    "편의점": {"color": "#A855F7", "size": 11, "show_label": False},
    "버스정류장": {"color": "#38BDF8", "size": 11, "show_label": False},
}

SUN_SVG_INNER = (
    '<circle cx="12" cy="12" r="4"></circle>'
    '<line x1="12" y1="2" x2="12" y2="5"></line>'
    '<line x1="12" y1="19" x2="12" y2="22"></line>'
    '<line x1="4.93" y1="4.93" x2="7.05" y2="7.05"></line>'
    '<line x1="16.95" y1="16.95" x2="19.07" y2="19.07"></line>'
    '<line x1="2" y1="12" x2="5" y2="12"></line>'
    '<line x1="19" y1="12" x2="22" y2="12"></line>'
    '<line x1="4.93" y1="19.07" x2="7.05" y2="16.95"></line>'
    '<line x1="16.95" y1="7.05" x2="19.07" y2="4.93"></line>'
)

MOON_SVG_INNER = (
    '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path>'
)

USER_TYPES: Dict[str, Dict] = {
    "사회초년생": {
        "id": "ut_young",
        "summary": "10~20평대 | 층수 전체 | 구축 | 위치 전체",
        "reason": "예산 효율성 및 초기 자본 고려",
        "areas": ["area_10", "area_20"],
        "floors": ["floor_low", "floor_mid", "floor_high"],
        "ages": ["age_old"],
        "svg_inner": '<rect x="2" y="7" width="20" height="14" rx="2" ry="2"></rect><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"></path>',
    },
    "신혼부부": {
        "id": "ut_newlywed",
        "summary": "20~30평대 | 중층 및 고층 | 신축 | 위치 전체",
        "reason": "쾌적한 주거 환경 및 선호도 반영",
        "areas": ["area_20", "area_30_early", "area_30_mid"],
        "floors": ["floor_mid", "floor_high"],
        "ages": ["age_new"],
        "svg_inner": '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle><path d="M23 21v-2a4 4 0 0 0-3-3.87"></path><path d="M16 3.13a4 4 0 0 1 0 7.75"></path>',
    },
    "출산 예정 부부": {
        "id": "ut_expecting",
        "summary": "30평대 | 저층 및 중층 | 신축 | 위치 전체",
        "reason": "육아 편의성 및 안전한 이동 고려",
        "areas": ["area_30_early", "area_30_mid"],
        "floors": ["floor_low", "floor_mid"],
        "ages": ["age_new"],
        "svg_inner": '<circle cx="9" cy="19" r="2"></circle><circle cx="17" cy="19" r="2"></circle><path d="M5 17h14v-5H7L5 7H2"></path><path d="M12 12V6a5 5 0 0 1 5 5v1"></path>',
    },
    "자녀 양육 가구": {
        "id": "ut_parenting",
        "summary": "30~40평대 | 저층 및 중층 | 신축·구축 전체 | 위치 전체",
        "reason": "넓은 공간 및 학군·생활 편의 고려",
        "areas": ["area_30_early", "area_30_mid", "area_40"],
        "floors": ["floor_low", "floor_mid"],
        "ages": ["age_new", "age_old"],
        "svg_inner": '<path d="M3 9.5L12 3l9 6.5V20a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V9.5z"></path><path d="M9 21V12h6v9"></path>',
    },
    "중장년층": {
        "id": "ut_middle",
        "summary": "30~40평대 | 층수 전체 | 신축·구축 전체 | 위치 전체",
        "reason": "안정적인 주거 공간 확보",
        "areas": ["area_30_early", "area_30_mid", "area_40"],
        "floors": ["floor_low", "floor_mid", "floor_high"],
        "ages": ["age_new", "age_old"],
        "svg_inner": '<rect x="4" y="2" width="16" height="20" rx="2" ry="2"></rect><line x1="9" y1="6" x2="15" y2="6"></line><line x1="9" y1="10" x2="15" y2="10"></line><line x1="9" y1="14" x2="15" y2="14"></line><line x1="12" y1="18" x2="12" y2="22"></line>',
    },
    "은퇴·노년층": {
        "id": "ut_senior",
        "summary": "20~30평대 | 저층 및 중층 | 신축·구축 전체 | 위치 전체",
        "reason": "관리 편의성 및 이동 안전성 고려",
        "areas": ["area_20", "area_30_early", "area_30_mid"],
        "floors": ["floor_low", "floor_mid"],
        "ages": ["age_new", "age_old"],
        "svg_inner": '<path d="M12 22v-7"></path><path d="M7 15h10a4 4 0 0 0-1.5-7.7A5 5 0 0 0 6.5 9 3.5 3.5 0 0 0 7 15z"></path><line x1="4" y1="22" x2="20" y2="22"></line>',
    },
}

BUSAN_GUGUN_INFO: Dict[str, Dict] = {
    "강서구": {
        "coords": (35.1585, 128.9320),
        "desc": "명지국제신도시와 에코델타시티 중심의 대규모 택지 개발 지역으로, 신축 대단지 비중이 높고 서부산권 산업단지 직주근접성이 우수합니다.",
    },
    "금정구": {
        "coords": (35.2428, 129.0925),
        "desc": "부산대학교 상권 및 도시철도 1호선 축을 따라 주거지가 형성되어 있으며, 전통적인 교육 여건과 금정산·온천천 등 쾌적한 자연환경을 갖추고 있습니다.",
    },
    "기장군": {
        "coords": (35.2446, 129.2223),
        "desc": "정관신도시·일광신도시 및 오시리아 관광단지 배후 주거지로, 계획도시 기반의 공원·학교 인프라와 동해선 광역전철 접근성을 보유하고 있습니다.",
    },
    "남구": {
        "coords": (35.1365, 129.0843),
        "desc": "대연동·용호동 중심의 우수 학군과 대학가, 문현금융단지 배후 수요를 갖추고 있으며 도시철도 2호선과 광안대교 접근성이 뛰어납니다.",
    },
    "동구": {
        "coords": (35.1293, 129.0455),
        "desc": "부산역 KTX 광역교통 거점과 북항 재개발 권역에 인접해 있으며, 도심 재생 및 신축 주상복합 공급으로 주거 환경이 빠르게 개선되고 있습니다.",
    },
    "동래구": {
        "coords": (35.2048, 129.0837),
        "desc": "사직·명륜·온천동을 중심으로 명문 학군, 백화점·대형마트 상권, 도시철도 1·3·4호선 환승망이 결합된 부산 대표 전통 주거 선호 지역입니다.",
    },
    "부산진구": {
        "coords": (35.1628, 129.0531),
        "desc": "서면 중심상업지구와 시민공원 인근 대규모 정비사업 단지가 밀집해 있으며, 도시철도 1·2호선 교차로 부산 전역 이동이 매우 편리합니다.",
    },
    "북구": {
        "coords": (35.2091, 129.0050),
        "desc": "화명신도시와 덕천 교통 요충지를 보유하고 있으며, 낙동강 생태공원·대형마트·종합병원 등 안정적인 생활 편의 인프라가 잘 구축되어 있습니다.",
    },
    "사상구": {
        "coords": (35.1526, 128.9913),
        "desc": "도시철도 2호선·부산김해경전철·부전마산복선전철이 지나는 서부산 교통 허브로, 삼락생태공원과 생활권 재정비 사업이 활발합니다.",
    },
    "사하구": {
        "coords": (35.1045, 128.9748),
        "desc": "하단·당리·괴정 역세권 중심의 실거주 대단지가 풍부하며, 대형 의료기관과 을숙도 생태공원 등 생활·여가 인프라가 고르게 분포합니다.",
    },
    "서구": {
        "coords": (35.0979, 129.0242),
        "desc": "동아대병원·부산대병원·고신대병원 등 대학병원 의료벨트가 밀집해 있으며, 대신동 학군과 송도해수욕장 연안 주거권을 함께 갖추고 있습니다.",
    },
    "수영구": {
        "coords": (35.1563, 129.1130),
        "desc": "광안리 해변 생활권과 남천동 학원가, 도시철도 2·3호선 환승 역세권을 기반으로 젊은 층과 실수요자의 주거 선호도가 매우 높은 지역입니다.",
    },
    "연제구": {
        "coords": (35.1762, 129.0797),
        "desc": "부산시청·법원·검찰청 등 행정·법조타운 중심지로, 연산역·시청역 역세권 신축 브랜드 단지와 평지 위주의 편리한 보행 환경을 갖추고 있습니다.",
    },
    "영도구": {
        "coords": (35.0912, 129.0679),
        "desc": "남항대교·부산항대교를 통해 서부산과 동부산 해안순환도로망에 직결되며, 해양클러스터 및 해안 조망 주거지가 형성되어 있습니다.",
    },
    "중구": {
        "coords": (35.1062, 129.0323),
        "desc": "남포동·광복동 전통 도심 상권과 백화점, 자갈치 시장 등 풍부한 상업 인프라 및 도시철도 1호선 역세권 접근성을 보유한 원도심입니다.",
    },
    "해운대구": {
        "coords": (35.1631, 129.1636),
        "desc": "센텀시티 백화점·업무지구, 마린시티, 좌동 신시가지 학군 및 해운대 해변 인프라를 모두 갖춘 부산 핵심 주거·상업·문화 중심지입니다.",
    },
}

BUSAN_DONG_COORDS: Dict[str, Tuple[float, float]] = {
    "우동": (35.1665, 129.1462),
    "중동": (35.1628, 129.1735),
    "좌동": (35.1725, 129.1778),
    "재송동": (35.1892, 129.1238),
    "반여동": (35.2023, 129.1294),
    "남천동": (35.1425, 129.1105),
    "광안동": (35.1582, 129.1135),
    "민락동": (35.1575, 129.1268),
    "수영동": (35.1684, 129.1159),
    "대연동": (35.1369, 129.0942),
    "용호동": (35.1197, 129.1121),
    "문현동": (35.1456, 129.0702),
    "명륜동": (35.2098, 129.0815),
    "온천동": (35.2116, 129.0685),
    "사직동": (35.1972, 129.0605),
    "안락동": (35.1965, 129.1045),
    "연산동": (35.1842, 129.0865),
    "거제동": (35.1885, 129.0695),
    "부전동": (35.1605, 129.0602),
    "전포동": (35.1558, 129.0685),
    "초읍동": (35.1815, 129.0485),
    "양정동": (35.1722, 129.0715),
    "개금동": (35.1525, 129.0225),
    "가야동": (35.1538, 129.0385),
    "당감동": (35.1652, 129.0365),
    "화명동": (35.2325, 129.0135),
    "덕천동": (35.2108, 129.0085),
    "만덕동": (35.2115, 129.0352),
    "구포동": (35.1978, 128.9985),
    "장전동": (35.2345, 129.0865),
    "구서동": (35.2552, 129.0908),
    "부곡동": (35.2258, 129.0912),
    "명지동": (35.0958, 128.9095),
    "강동동": (35.1575, 128.9502),
    "지사동": (35.1518, 128.8355),
    "정관읍": (35.3235, 129.1765),
    "일광읍": (35.2652, 129.2315),
    "기장읍": (35.2412, 129.2145),
    "하단동": (35.1065, 128.9665),
    "당리동": (35.1045, 128.9765),
    "괴정동": (35.0998, 128.9922),
    "다대동": (35.0565, 128.9695),
    "주례동": (35.1502, 129.0065),
    "엄궁동": (35.1285, 128.9725),
    "괘법동": (35.1635, 128.9835),
    "서대신동": (35.1185, 129.0155),
    "동대신동": (35.1165, 129.0235),
    "암남동": (35.0778, 129.0175),
    "초량동": (35.1195, 129.0385),
    "범일동": (35.1385, 129.0575),
    "동삼동": (35.0785, 129.0755),
    "영선동": (35.0865, 129.0485),
}

AREA_KEYS = ["area_10", "area_20", "area_30_early", "area_30_mid", "area_40", "area_50"]
FLOOR_KEYS = ["floor_low", "floor_mid", "floor_high"]
AGE_KEYS = ["age_new", "age_old"]


def _get_infra_categories(is_dark: bool) -> Dict[str, Dict]:
    return DARK_INFRA_CATEGORIES if is_dark else LIGHT_INFRA_CATEGORIES


def _get_line_colors(is_dark: bool) -> List[str]:
    return DARK_LINE_COLORS if is_dark else LIGHT_LINE_COLORS


def _svg_to_data_uri(svg_inner: str, stroke_color: str, fill_color: str = "none") -> str:
    svg_xml = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" '
        f'width="28" height="28" stroke="{stroke_color}" stroke-width="2" '
        f'fill="{fill_color}" stroke-linecap="round" stroke-linejoin="round">{svg_inner}</svg>'
    )
    b64 = base64.b64encode(svg_xml.encode("utf-8")).decode("utf-8")
    return f"data:image/svg+xml;base64,{b64}"


def _build_theme_toggle_css(is_dark: bool) -> str:
    sun_track = _svg_to_data_uri(SUN_SVG_INNER, "#93C5FD" if is_dark else "#E0F2FE", "none")
    moon_track = _svg_to_data_uri(MOON_SVG_INNER, "#7DD3FC" if is_dark else "#DBEAFE", "none")
    sun_knob = _svg_to_data_uri(SUN_SVG_INNER, "#F59E0B", "#FDE047")
    moon_knob = _svg_to_data_uri(MOON_SVG_INNER, "#00F0FF", "rgba(0, 240, 255, 0.30)")

    if is_dark:
        track_grad = "linear-gradient(135deg, #071124 0%, #0E2654 100%)"
        track_border = "1.5px solid #00E5FF"
        track_shadow = "0 0 18px rgba(0, 229, 255, 0.45), inset 0 0 10px rgba(0, 229, 255, 0.18)"
        track_hover_shadow = "0 0 26px rgba(0, 240, 255, 0.72), inset 0 0 12px rgba(0, 240, 255, 0.28)"
        knob_pos = "left: calc(100% - 37px);"
        knob_bg = "#0A1E44"
        knob_border = "1.5px solid #00F0FF"
        knob_shadow = "0 0 14px rgba(0, 240, 255, 0.90), inset 0 0 6px rgba(0, 240, 255, 0.35)"
        knob_icon = moon_knob
    else:
        track_grad = "linear-gradient(135deg, #1D4ED8 0%, #38BDF8 100%)"
        track_border = "1.5px solid #93C5FD"
        track_shadow = "0 4px 14px rgba(37, 99, 235, 0.35), 0 0 18px rgba(56, 189, 248, 0.40)"
        track_hover_shadow = "0 6px 20px rgba(37, 99, 235, 0.50), 0 0 24px rgba(56, 189, 248, 0.60)"
        knob_pos = "left: 4px;"
        knob_bg = "#FFFFFF"
        knob_border = "1.5px solid #FDE047"
        knob_shadow = "0 0 12px rgba(250, 204, 21, 0.85), 0 2px 6px rgba(15, 23, 42, 0.22)"
        knob_icon = sun_knob

    return f"""
        .st-key-theme_toggle_switch {{
            display: flex !important;
            justify-content: flex-end !important;
            align-items: center !important;
            width: 100% !important;
            padding-top: 6px !important;
        }}
        .st-key-theme_toggle_switch > div {{
            width: auto !important;
        }}
        .st-key-theme_toggle_switch button {{
            position: relative !important;
            width: 84px !important;
            min-width: 84px !important;
            max-width: 84px !important;
            height: 42px !important;
            min-height: 42px !important;
            padding: 0 !important;
            border-radius: 999px !important;
            border: {track_border} !important;
            background: {track_grad} !important;
            background-image: url("{sun_track}"), url("{moon_track}"), {track_grad} !important;
            background-position: 11px center, calc(100% - 11px) center, center !important;
            background-size: 17px 17px, 16px 16px, 100% 100% !important;
            background-repeat: no-repeat, no-repeat, no-repeat !important;
            box-shadow: {track_shadow} !important;
            cursor: pointer !important;
            overflow: visible !important;
            transition: all 0.25s ease !important;
        }}
        .st-key-theme_toggle_switch button:hover {{
            box-shadow: {track_hover_shadow} !important;
            transform: translateY(-1px) !important;
        }}
        .st-key-theme_toggle_switch button p,
        .st-key-theme_toggle_switch button span {{
            display: none !important;
        }}
        .st-key-theme_toggle_switch button::after {{
            content: "";
            position: absolute;
            top: 50%;
            transform: translateY(-50%);
            {knob_pos}
            width: 32px;
            height: 32px;
            border-radius: 50%;
            background-color: {knob_bg};
            background-image: url("{knob_icon}");
            background-position: center;
            background-size: 19px 19px;
            background-repeat: no-repeat;
            border: {knob_border};
            box-shadow: {knob_shadow};
            transition: all 0.25s ease;
        }}
    """


def _build_pictogram_button_css(is_dark: bool) -> str:
    rules: List[str] = []
    for u_info in USER_TYPES.values():
        key_cls = f"st-key-{u_info['id']}"
        if is_dark:
            uri_default = _svg_to_data_uri(u_info["svg_inner"], "#7DD3FC")
            uri_active = _svg_to_data_uri(u_info["svg_inner"], "#00F0FF")
            rules.append(
                f"""
                .{key_cls} button {{
                    height: 84px !important;
                    width: 100% !important;
                    display: flex !important;
                    flex-direction: column !important;
                    align-items: center !important;
                    justify-content: center !important;
                    gap: 6px !important;
                    border-radius: 12px !important;
                    padding: 8px 4px !important;
                    background: linear-gradient(180deg, #0D1B36 0%, #071022 100%) !important;
                    border: 1.5px solid rgba(56, 189, 248, 0.38) !important;
                    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.45), 0 0 12px rgba(37, 99, 235, 0.22) !important;
                    color: #E0F2FE !important;
                    transition: all 0.22s ease !important;
                }}
                .{key_cls} button p {{
                    font-size: 0.78rem !important;
                    font-weight: 700 !important;
                    color: #E0F2FE !important;
                    margin: 0 !important;
                    line-height: 1.2 !important;
                }}
                .{key_cls} button::before {{
                    content: "";
                    display: block;
                    width: 26px;
                    height: 26px;
                    background-image: url("{uri_default}");
                    background-repeat: no-repeat;
                    background-position: center;
                    background-size: contain;
                    filter: drop-shadow(0 0 6px rgba(56, 189, 248, 0.60));
                }}
                .{key_cls} button:hover {{
                    border-color: #38BDF8 !important;
                    background: linear-gradient(180deg, #12264D 0%, #0A1833 100%) !important;
                    box-shadow: 0 0 20px rgba(56, 189, 248, 0.48), inset 0 0 12px rgba(56, 189, 248, 0.18) !important;
                    transform: translateY(-1px);
                }}
                .{key_cls} button[kind="primary"] {{
                    background: linear-gradient(180deg, #0E2A5C 0%, #081A3D 100%) !important;
                    border: 2px solid #00E5FF !important;
                    box-shadow: 0 0 18px rgba(0, 229, 255, 0.65), 0 0 32px rgba(37, 99, 235, 0.50), inset 0 0 14px rgba(0, 229, 255, 0.28) !important;
                }}
                .{key_cls} button[kind="primary"] p,
                .{key_cls} button[kind="primary"] span {{
                    color: #67E8F9 !important;
                    font-weight: 800 !important;
                    text-shadow: 0 0 10px rgba(0, 229, 255, 0.70);
                }}
                .{key_cls} button[kind="primary"]::before {{
                    background-image: url("{uri_active}");
                    filter: drop-shadow(0 0 8px rgba(0, 240, 255, 0.95));
                }}
                """
            )
        else:
            uri_default = _svg_to_data_uri(u_info["svg_inner"], "#3B82F6")
            uri_active = _svg_to_data_uri(u_info["svg_inner"], "#1D4ED8")
            rules.append(
                f"""
                .{key_cls} button {{
                    height: 84px !important;
                    width: 100% !important;
                    display: flex !important;
                    flex-direction: column !important;
                    align-items: center !important;
                    justify-content: center !important;
                    gap: 6px !important;
                    border-radius: 12px !important;
                    padding: 8px 4px !important;
                    background: linear-gradient(180deg, #FFFFFF 0%, #F0F7FF 100%) !important;
                    border: 1.5px solid rgba(59, 130, 246, 0.34) !important;
                    box-shadow: 0 3px 10px rgba(37, 99, 235, 0.10), 0 0 10px rgba(56, 189, 248, 0.12) !important;
                    color: #1E3A8A !important;
                    transition: all 0.22s ease !important;
                }}
                .{key_cls} button p {{
                    font-size: 0.78rem !important;
                    font-weight: 700 !important;
                    color: #1E3A8A !important;
                    margin: 0 !important;
                    line-height: 1.2 !important;
                }}
                .{key_cls} button::before {{
                    content: "";
                    display: block;
                    width: 26px;
                    height: 26px;
                    background-image: url("{uri_default}");
                    background-repeat: no-repeat;
                    background-position: center;
                    background-size: contain;
                    filter: drop-shadow(0 0 4px rgba(59, 130, 246, 0.35));
                }}
                .{key_cls} button:hover {{
                    border-color: #3B82F6 !important;
                    background: linear-gradient(180deg, #FFFFFF 0%, #E0F2FE 100%) !important;
                    box-shadow: 0 4px 16px rgba(37, 99, 235, 0.24), 0 0 18px rgba(56, 189, 248, 0.32) !important;
                    transform: translateY(-1px);
                }}
                .{key_cls} button[kind="primary"] {{
                    background: linear-gradient(180deg, #EFF6FF 0%, #DBEAFE 100%) !important;
                    border: 2px solid #2563EB !important;
                    box-shadow: 0 0 18px rgba(37, 99, 235, 0.48), 0 0 28px rgba(56, 189, 248, 0.35), inset 0 0 12px rgba(147, 197, 253, 0.45) !important;
                }}
                .{key_cls} button[kind="primary"] p,
                .{key_cls} button[kind="primary"] span {{
                    color: #1D4ED8 !important;
                    font-weight: 800 !important;
                }}
                .{key_cls} button[kind="primary"]::before {{
                    background-image: url("{uri_active}");
                    filter: drop-shadow(0 0 6px rgba(37, 99, 235, 0.65));
                }}
                """
            )
    return "\n".join(rules)


def inject_custom_css(is_dark: bool) -> None:
    picto_css = _build_pictogram_button_css(is_dark)
    toggle_css = _build_theme_toggle_css(is_dark)

    common_attrib_hide = """
        .mapboxgl-ctrl-attrib,
        .maplibregl-ctrl-attrib,
        .mapboxgl-ctrl-bottom-left,
        .mapboxgl-ctrl-bottom-right,
        .maplibregl-ctrl-bottom-left,
        .maplibregl-ctrl-bottom-right,
        .mapboxgl-ctrl-logo,
        .maplibregl-ctrl-logo,
        details.mapboxgl-ctrl-attrib,
        details.maplibregl-ctrl-attrib {
            display: none !important;
            visibility: hidden !important;
            opacity: 0 !important;
            height: 0 !important;
            width: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
            pointer-events: none !important;
        }
        /* 지도 시각화 우측 상단 툴바(전체 화면 버튼 포함)를 왼쪽으로 이동 */
        [data-testid="stPlotlyChart"] .js-plotly-plot .plotly .modebar,
        .js-plotly-plot .plotly .modebar {
            position: absolute !important;
            right: 36px !important;
            z-index: 20 !important;
        }
        @keyframes snowmanDance {
            0%, 100% { transform: translateY(0px) rotate(-6deg); }
            25% { transform: translateY(-8px) rotate(0deg); }
            50% { transform: translateY(0px) rotate(6deg); }
            75% { transform: translateY(-6px) rotate(0deg); }
        }
        @keyframes armWaveLeft {
            0%, 100% { transform: rotate(-18deg); transform-origin: 42px 62px; }
            50% { transform: rotate(24deg); transform-origin: 42px 62px; }
        }
        @keyframes armWaveRight {
            0%, 100% { transform: rotate(18deg); transform-origin: 78px 62px; }
            50% { transform: rotate(-24deg); transform-origin: 78px 62px; }
        }
        .snowman-svg {
            animation: snowmanDance 0.9s infinite ease-in-out;
        }
        .snowman-arm-l {
            animation: armWaveLeft 0.55s infinite ease-in-out;
        }
        .snowman-arm-r {
            animation: armWaveRight 0.55s infinite ease-in-out;
        }
    """

    if is_dark:
        theme_css = f"""
        <style>
        .stApp {{
            background: radial-gradient(circle at 12% 10%, #0D1E3F 0%, #060D1E 45%, #030712 100%) !important;
            color: #F1F5F9 !important;
        }}
        [data-testid="stHeader"] {{
            background: rgba(4, 9, 20, 0.85) !important;
            backdrop-filter: blur(10px);
            border-bottom: 1px solid rgba(56, 189, 248, 0.18);
        }}
        [data-testid="stHeader"] svg,
        [data-testid="stSidebarCollapseButton"] svg,
        [data-testid="stExpandSidebarButton"] svg {{
            color: #7DD3FC !important;
            fill: #7DD3FC !important;
        }}
        [data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #070F22 0%, #050B18 100%) !important;
            border-right: 1.5px solid rgba(56, 189, 248, 0.34);
            box-shadow: 4px 0 28px rgba(0, 212, 255, 0.14);
        }}
        h1, h2, h3, h4, p, span, label, div, li {{
            color: #E2E8F0;
        }}
        [data-testid="stWidgetLabel"],
        [data-testid="stWidgetLabel"] p,
        [data-testid="stWidgetLabel"] label,
        [data-testid="stWidgetLabel"] span,
        [data-testid="stCheckbox"] label p,
        [data-testid="stCheckbox"] label span,
        [data-testid="stRadio"] label p,
        [data-testid="stRadio"] label span {{
            color: #E2E8F0 !important;
            font-weight: 600 !important;
        }}
        small, [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p {{
            color: #93C5FD !important;
        }}
        [data-testid="stTooltipIcon"] svg,
        [data-testid="stTooltipHoverTarget"] svg {{
            color: #7DD3FC !important;
            stroke: #7DD3FC !important;
            opacity: 0.95 !important;
        }}
        [data-testid="stFileUploader"] section,
        [data-testid="stFileUploaderDropzone"] {{
            background: linear-gradient(180deg, #0C1A36 0%, #071024 100%) !important;
            border: 1.5px dashed rgba(0, 229, 255, 0.58) !important;
            border-radius: 12px !important;
            box-shadow: 0 0 16px rgba(0, 212, 255, 0.18) !important;
        }}
        [data-testid="stFileUploaderDropzone"] *,
        [data-testid="stFileUploaderDropzoneInstructions"] span,
        [data-testid="stFileUploaderDropzoneInstructions"] div {{
            color: #E0F2FE !important;
        }}
        [data-testid="stFileUploaderDropzone"] small,
        [data-testid="stFileUploaderDropzoneInstructions"] small {{
            color: #93C5FD !important;
        }}
        [data-testid="stFileUploaderDropzone"] svg {{
            fill: #38BDF8 !important;
            color: #38BDF8 !important;
        }}
        [data-testid="stFileUploader"] section button,
        [data-testid="stFileUploaderDropzone"] button {{
            background: linear-gradient(135deg, #0E2B5C 0%, #091E42 100%) !important;
            color: #E0F2FE !important;
            border: 1.5px solid #38BDF8 !important;
            box-shadow: 0 0 12px rgba(56, 189, 248, 0.35) !important;
            font-weight: 700 !important;
        }}
        [data-testid="stFileUploader"] section button:hover,
        [data-testid="stFileUploaderDropzone"] button:hover {{
            background: linear-gradient(135deg, #0284C7 0%, #00D4FF 100%) !important;
            color: #030712 !important;
        }}
        [data-testid="stFileUploaderFile"],
        [data-testid="stFileUploaderFile"] div,
        [data-testid="stFileUploaderFile"] span,
        [data-testid="stFileUploaderFileName"],
        [data-testid="stFileUploaderFileData"] * {{
            color: #F1F5F9 !important;
        }}
        [data-testid="stFileUploaderFile"] small {{
            color: #93C5FD !important;
        }}
        [data-testid="stFileUploaderFile"] svg,
        [data-testid="stFileUploaderDeleteBtn"] svg {{
            fill: #7DD3FC !important;
            color: #7DD3FC !important;
        }}
        div[data-baseweb="input"],
        div[data-baseweb="select"] > div {{
            background-color: #09142B !important;
            color: #F8FAFC !important;
            border-radius: 10px !important;
            border: 1.5px solid rgba(56, 189, 248, 0.45) !important;
            box-shadow: 0 0 12px rgba(37, 99, 235, 0.18) !important;
        }}
        div[data-baseweb="base-input"] {{
            background-color: transparent !important;
            border: none !important;
            box-shadow: none !important;
        }}
        div[data-baseweb="input"] input {{
            background-color: transparent !important;
            color: #F8FAFC !important;
            -webkit-text-fill-color: #F8FAFC !important;
            caret-color: #00E5FF !important;
        }}
        div[data-baseweb="input"] input::placeholder {{
            color: #7DA2C8 !important;
            -webkit-text-fill-color: #7DA2C8 !important;
            opacity: 1 !important;
        }}
        div[data-baseweb="input"] button,
        [data-testid="stTextInput"] button {{
            background-color: transparent !important;
            border: none !important;
            color: #7DD3FC !important;
        }}
        div[data-baseweb="input"] button svg,
        [data-testid="stTextInput"] button svg,
        div[data-baseweb="select"] svg {{
            fill: #7DD3FC !important;
            color: #7DD3FC !important;
        }}
        div[data-baseweb="select"] span,
        div[data-baseweb="select"] div {{
            color: #F1F5F9 !important;
        }}
        div[data-baseweb="select"] > div:focus-within,
        div[data-baseweb="input"]:focus-within {{
            border-color: #00E5FF !important;
            box-shadow: 0 0 0 2px rgba(0, 229, 255, 0.28), 0 0 18px rgba(0, 229, 255, 0.48) !important;
        }}
        div[data-baseweb="popover"] ul,
        ul[role="listbox"] {{
            background-color: #081226 !important;
            border: 1.5px solid rgba(56, 189, 248, 0.48) !important;
        }}
        ul[role="listbox"] li {{
            background-color: #081226 !important;
            color: #E2E8F0 !important;
        }}
        ul[role="listbox"] li:hover,
        ul[role="listbox"] li[aria-selected="true"] {{
            background-color: #132C5C !important;
            color: #67E8F9 !important;
        }}
        [data-testid="stNumberInput"] button {{
            background-color: #0E1F40 !important;
            color: #7DD3FC !important;
            border-color: rgba(56, 189, 248, 0.35) !important;
        }}
        [data-testid="stNumberInput"] button svg {{
            fill: #7DD3FC !important;
            color: #7DD3FC !important;
        }}
        [data-testid="stAlert"] {{
            background-color: rgba(14, 34, 72, 0.92) !important;
            border: 1.5px solid rgba(56, 189, 248, 0.48) !important;
            color: #E0F2FE !important;
        }}
        [data-testid="stAlert"] p {{
            color: #E0F2FE !important;
        }}
        .dashboard-title {{
            font-size: 1.75rem;
            font-weight: 800;
            background: linear-gradient(90deg, #E0F2FE 0%, #38BDF8 45%, #00F0FF 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            filter: drop-shadow(0 0 14px rgba(0, 229, 255, 0.48));
            letter-spacing: -0.02em;
            margin-bottom: 0.25rem;
        }}
        .dashboard-subtitle {{
            font-size: 0.9rem;
            color: #93C5FD !important;
            margin-bottom: 1rem;
        }}
        .section-label {{
            font-size: 0.89rem;
            font-weight: 800;
            color: #7DD3FC !important;
            margin: 0.95rem 0 0.5rem 0;
            padding-bottom: 0.34rem;
            border-bottom: 2px solid transparent;
            border-image: linear-gradient(90deg, #00E5FF 0%, #2563EB 58%, rgba(37, 99, 235, 0.05) 100%) 1;
            text-shadow: 0 0 12px rgba(0, 229, 255, 0.45);
        }}
        .card-container {{
            background: linear-gradient(180deg, rgba(13, 27, 54, 0.92) 0%, rgba(7, 15, 34, 0.96) 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.42);
            border-radius: 14px;
            padding: 16px 20px;
            box-shadow: 0 6px 24px rgba(0, 0, 0, 0.55), 0 0 22px rgba(0, 212, 255, 0.22);
            margin-bottom: 12px;
        }}
        .notice-card {{
            background: linear-gradient(135deg, rgba(12, 26, 54, 0.95) 0%, rgba(7, 16, 36, 0.95) 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.38);
            border-left: 4px solid #00E5FF;
            border-radius: 13px;
            padding: 12px 16px;
            font-size: 0.84rem;
            line-height: 1.6;
            color: #E2E8F0 !important;
            box-shadow: 0 6px 20px rgba(0, 0, 0, 0.48), 0 0 16px rgba(0, 229, 255, 0.18);
            margin-bottom: 12px;
        }}
        .region-card {{
            background: linear-gradient(135deg, rgba(14, 34, 72, 0.95) 0%, rgba(8, 22, 52, 0.96) 100%);
            border: 1.5px solid rgba(0, 229, 255, 0.45);
            border-radius: 13px;
            padding: 12px 16px;
            font-size: 0.86rem;
            line-height: 1.55;
            color: #F1F5F9 !important;
            box-shadow: 0 6px 24px rgba(0, 0, 0, 0.50), 0 0 22px rgba(0, 229, 255, 0.24), inset 0 1px 0 rgba(125, 211, 252, 0.22);
            margin-bottom: 12px;
        }}
        .region-card-title {{
            font-weight: 800;
            color: #38BDF8 !important;
            text-shadow: 0 0 12px rgba(0, 229, 255, 0.55);
            margin-bottom: 4px;
            font-size: 0.95rem;
        }}
        .api-status-badge {{
            background-color: rgba(15, 23, 42, 0.90);
            border: 1px solid rgba(100, 116, 139, 0.55);
            border-radius: 9px;
            padding: 7px 10px;
            font-size: 0.76rem;
            color: #E2E8F0 !important;
            margin-top: 4px;
        }}
        .api-status-badge.active {{
            background: linear-gradient(135deg, rgba(14, 39, 86, 0.95) 0%, rgba(8, 26, 62, 0.95) 100%);
            border: 1.5px solid #38BDF8;
            color: #7DD3FC !important;
            font-weight: 700;
            box-shadow: 0 0 14px rgba(56, 189, 248, 0.35);
        }}
        .api-status-badge.kakao-ok {{
            background: linear-gradient(135deg, rgba(66, 48, 12, 0.88) 0%, rgba(45, 32, 8, 0.94) 100%);
            border: 1.5px solid #FACC15;
            color: #FEF08A !important;
            font-weight: 700;
            box-shadow: 0 0 14px rgba(250, 204, 21, 0.30);
        }}
        .api-status-badge.hybrid-ok {{
            background: linear-gradient(135deg, rgba(8, 51, 68, 0.92) 0%, rgba(12, 36, 76, 0.95) 100%);
            border: 1.5px solid #00E5FF;
            color: #67E8F9 !important;
            font-weight: 700;
            box-shadow: 0 0 16px rgba(0, 229, 255, 0.38);
        }}
        .api-status-badge.error {{
            background-color: rgba(69, 10, 10, 0.88);
            border: 1.5px solid #F87171;
            color: #FECACA !important;
            font-weight: 600;
            box-shadow: 0 0 12px rgba(248, 113, 113, 0.30);
        }}
        .rec-box {{
            background: linear-gradient(180deg, rgba(14, 30, 62, 0.95) 0%, rgba(8, 18, 40, 0.96) 100%);
            border: 1.5px solid rgba(0, 229, 255, 0.45);
            border-radius: 11px;
            padding: 10px 12px;
            font-size: 0.8rem;
            line-height: 1.5;
            color: #F1F5F9 !important;
            box-shadow: 0 0 16px rgba(0, 229, 255, 0.22);
            margin: 8px 0;
        }}
        div.stButton > button[kind="primary"] {{
            background: linear-gradient(135deg, #1D4ED8 0%, #0284C7 55%, #00D4FF 100%) !important;
            color: #FFFFFF !important;
            border: 1.5px solid #67E8F9 !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            box-shadow: 0 0 18px rgba(0, 212, 255, 0.55), 0 0 32px rgba(37, 99, 235, 0.45), inset 0 1px 2px rgba(255, 255, 255, 0.45) !important;
            transition: all 0.22s ease !important;
        }}
        div.stButton > button[kind="primary"]:hover {{
            background: linear-gradient(135deg, #2563EB 0%, #0EA5E9 52%, #22D3EE 100%) !important;
            border-color: #A5F3FC !important;
            box-shadow: 0 0 26px rgba(0, 240, 255, 0.80), 0 0 42px rgba(37, 99, 235, 0.65) !important;
            transform: translateY(-1px);
        }}
        div.stButton > button[kind="primary"] p,
        div.stButton > button[kind="primary"] span {{
            color: #FFFFFF !important;
            text-shadow: 0 0 10px rgba(255, 255, 255, 0.55);
        }}
        div.stButton > button[kind="secondary"] {{
            background: linear-gradient(180deg, #0D1C38 0%, #071124 100%) !important;
            color: #E0F2FE !important;
            border: 1.5px solid rgba(56, 189, 248, 0.40) !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 3px 12px rgba(0, 0, 0, 0.45), 0 0 12px rgba(37, 99, 235, 0.20) !important;
            transition: all 0.22s ease !important;
        }}
        div.stButton > button[kind="secondary"]:hover {{
            border-color: #00E5FF !important;
            background: linear-gradient(180deg, #132B57 0%, #0A1B3A 100%) !important;
            box-shadow: 0 0 20px rgba(0, 229, 255, 0.48), inset 0 0 10px rgba(56, 189, 248, 0.18) !important;
            transform: translateY(-1px);
        }}
        div.stButton > button[kind="secondary"] p,
        div.stButton > button[kind="secondary"] span {{
            color: #E0F2FE !important;
        }}
        .st-key-btn_apply_rec button {{
            width: 100% !important;
            background: linear-gradient(135deg, #0C2554 0%, #083358 100%) !important;
            color: #67E8F9 !important;
            font-weight: 800 !important;
            border: 2px solid #00E5FF !important;
            box-shadow: 0 0 18px rgba(0, 229, 255, 0.52), 0 0 28px rgba(37, 99, 235, 0.42) !important;
            border-radius: 10px !important;
            transition: all 0.22s ease !important;
        }}
        .st-key-btn_apply_rec button p,
        .st-key-btn_apply_rec button span {{
            color: #67E8F9 !important;
            font-weight: 800 !important;
            text-shadow: 0 0 8px rgba(0, 229, 255, 0.55);
        }}
        .st-key-btn_apply_rec button:hover {{
            background: linear-gradient(135deg, #0284C7 0%, #00E5FF 100%) !important;
            box-shadow: 0 0 26px rgba(0, 240, 255, 0.80) !important;
        }}
        .st-key-btn_apply_rec button:hover p,
        .st-key-btn_apply_rec button:hover span {{
            color: #030712 !important;
            text-shadow: none;
        }}
        {toggle_css}
        {picto_css}
        .detail-grid-2x4 {{
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 11px;
            margin-top: 12px;
        }}
        .detail-metric-card {{
            position: relative;
            background: linear-gradient(180deg, rgba(15, 31, 64, 0.94) 0%, rgba(8, 17, 38, 0.97) 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.44);
            border-top: 3.5px solid #00E5FF;
            border-radius: 13px;
            padding: 12px 14px;
            box-shadow: 0 6px 20px rgba(0, 0, 0, 0.55), 0 0 18px rgba(0, 229, 255, 0.22), inset 0 1px 0 rgba(125, 211, 252, 0.20);
            transition: all 0.22s ease;
        }}
        .detail-metric-card:hover {{
            border-color: #00F0FF;
            border-top-color: #67E8F9;
            box-shadow: 0 8px 26px rgba(0, 0, 0, 0.65), 0 0 28px rgba(0, 229, 255, 0.48), inset 0 0 14px rgba(0, 229, 255, 0.14);
            transform: translateY(-2px);
        }}
        .detail-metric-label {{
            font-size: 0.74rem;
            font-weight: 700;
            color: #38BDF8 !important;
            text-shadow: 0 0 8px rgba(56, 189, 248, 0.42);
            margin-bottom: 5px;
        }}
        .detail-metric-value {{
            font-size: 0.95rem;
            font-weight: 800;
            color: #F8FAFC !important;
            word-break: keep-all;
            line-height: 1.38;
        }}
        .infra-badge-bar {{
            display: flex;
            flex-wrap: wrap;
            gap: 7px;
            margin: 6px 0 10px 0;
        }}
        .infra-badge {{
            display: inline-flex;
            align-items: center;
            gap: 6px;
            background: linear-gradient(180deg, #0E1F40 0%, #071228 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.42);
            border-radius: 999px;
            padding: 4px 11px;
            font-size: 0.76rem;
            font-weight: 700;
            color: #E0F2FE !important;
            box-shadow: 0 0 12px rgba(0, 212, 255, 0.20);
        }}
        .infra-dot {{
            width: 9px;
            height: 9px;
            border-radius: 50%;
            display: inline-block;
            box-shadow: 0 0 8px currentColor;
        }}
        [data-testid="stPlotlyChart"] {{
            border-radius: 14px !important;
            border: 1.5px solid rgba(0, 229, 255, 0.44) !important;
            box-shadow: 0 6px 26px rgba(0, 0, 0, 0.58), 0 0 22px rgba(0, 212, 255, 0.24) !important;
            background-color: #071124 !important;
            padding: 6px !important;
            margin-bottom: 14px !important;
            overflow: hidden !important;
        }}
        [data-testid="stSidebar"] [data-testid="stPlotlyChart"] {{
            padding: 4px !important;
            margin-bottom: 6px !important;
            box-shadow: 0 0 14px rgba(0, 212, 255, 0.18) !important;
        }}
        [data-testid="stExpander"] {{
            background: linear-gradient(180deg, #0C1B38 0%, #071124 100%) !important;
            border: 1.5px solid rgba(56, 189, 248, 0.44) !important;
            border-radius: 12px !important;
            box-shadow: 0 4px 18px rgba(0, 0, 0, 0.48), 0 0 16px rgba(0, 212, 255, 0.20) !important;
            margin-top: 6px !important;
            position: relative !important;
            z-index: 2 !important;
        }}
        [data-testid="stExpander"] summary,
        [data-testid="stExpander"] summary p,
        [data-testid="stExpander"] summary svg {{
            font-weight: 700 !important;
            color: #7DD3FC !important;
            fill: #7DD3FC !important;
        }}
        [data-testid="stDataFrame"] {{
            border-radius: 12px !important;
            border: 1.5px solid rgba(56, 189, 248, 0.42) !important;
            box-shadow: 0 4px 20px rgba(0, 0, 0, 0.50), 0 0 16px rgba(0, 212, 255, 0.18) !important;
            overflow: hidden !important;
        }}
        .empty-state-box {{
            background: linear-gradient(180deg, #0D1C38 0%, #071124 100%);
            border: 1.5px dashed #38BDF8;
            border-radius: 14px;
            padding: 36px 20px;
            text-align: center;
            font-size: 0.98rem;
            font-weight: 700;
            color: #7DD3FC !important;
            box-shadow: 0 0 22px rgba(0, 212, 255, 0.22);
            margin-top: 12px;
        }}
        .snowman-loader-wrap {{
            background: linear-gradient(180deg, #0E2144 0%, #071228 100%);
            border: 2px solid #00E5FF;
            border-radius: 16px;
            padding: 22px;
            text-align: center;
            box-shadow: 0 8px 28px rgba(0, 0, 0, 0.65), 0 0 28px rgba(0, 229, 255, 0.35);
            margin: 14px 0;
        }}
        .snowman-svg {{
            filter: drop-shadow(0 0 10px rgba(0, 229, 255, 0.45));
        }}
        {common_attrib_hide}
        </style>
        """
    else:
        theme_css = f"""
        <style>
        .stApp {{
            background: linear-gradient(180deg, #EEF6FF 0%, #F8FAFC 42%, #EFF6FF 100%) !important;
            color: #0F172A !important;
        }}
        [data-testid="stHeader"] {{
            background: rgba(248, 250, 252, 0.85) !important;
            backdrop-filter: blur(8px);
        }}
        [data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #FFFFFF 0%, #F4F9FF 100%) !important;
            border-right: 1.5px solid rgba(59, 130, 246, 0.22);
            box-shadow: 4px 0 22px rgba(37, 99, 235, 0.08);
        }}
        h1, h2, h3, h4, p, span, label, div {{
            color: #0F172A;
        }}
        .dashboard-title {{
            font-size: 1.72rem;
            font-weight: 800;
            background: linear-gradient(90deg, #1E3A8A 0%, #2563EB 52%, #0EA5E9 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            filter: drop-shadow(0 2px 10px rgba(37, 99, 235, 0.28));
            letter-spacing: -0.02em;
            margin-bottom: 0.25rem;
        }}
        .dashboard-subtitle {{
            font-size: 0.9rem;
            color: #334155 !important;
            margin-bottom: 1rem;
        }}
        .section-label {{
            font-size: 0.89rem;
            font-weight: 800;
            color: #1E3A8A !important;
            margin: 0.9rem 0 0.5rem 0;
            padding-bottom: 0.32rem;
            border-bottom: 2px solid transparent;
            border-image: linear-gradient(90deg, #2563EB 0%, #38BDF8 55%, rgba(56, 189, 248, 0.08) 100%) 1;
            text-shadow: 0 0 10px rgba(59, 130, 246, 0.16);
        }}
        .card-container {{
            background: linear-gradient(180deg, #FFFFFF 0%, #F4F9FF 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.30);
            border-radius: 14px;
            padding: 16px 20px;
            box-shadow: 0 4px 18px rgba(37, 99, 235, 0.12), 0 0 16px rgba(56, 189, 248, 0.14);
            margin-bottom: 12px;
        }}
        .notice-card {{
            background: linear-gradient(135deg, #FFFFFF 0%, #F0F7FF 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.32);
            border-left: 4px solid #2563EB;
            border-radius: 13px;
            padding: 12px 16px;
            font-size: 0.84rem;
            line-height: 1.6;
            color: #1E293B;
            box-shadow: 0 4px 15px rgba(37, 99, 235, 0.12), 0 0 14px rgba(56, 189, 248, 0.16);
            margin-bottom: 12px;
        }}
        .region-card {{
            background: linear-gradient(135deg, #EFF6FF 0%, #E0F2FE 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.42);
            border-radius: 13px;
            padding: 12px 16px;
            font-size: 0.86rem;
            line-height: 1.55;
            color: #0F172A;
            box-shadow: 0 4px 18px rgba(37, 99, 235, 0.15), 0 0 20px rgba(56, 189, 248, 0.20), inset 0 1px 0 rgba(255, 255, 255, 0.85);
            margin-bottom: 12px;
        }}
        .region-card-title {{
            font-weight: 800;
            color: #1D4ED8 !important;
            text-shadow: 0 0 8px rgba(59, 130, 246, 0.22);
            margin-bottom: 4px;
            font-size: 0.94rem;
        }}
        .api-status-badge {{
            background-color: #F8FAFC;
            border: 1px solid #CBD5E1;
            border-radius: 9px;
            padding: 7px 10px;
            font-size: 0.76rem;
            color: #334155;
            margin-top: 4px;
        }}
        .api-status-badge.active {{
            background: linear-gradient(135deg, #EFF6FF 0%, #E0F2FE 100%);
            border: 1.5px solid #60A5FA;
            color: #1D4ED8 !important;
            font-weight: 700;
            box-shadow: 0 0 12px rgba(59, 130, 246, 0.22);
        }}
        .api-status-badge.kakao-ok {{
            background: linear-gradient(135deg, #FEFCE8 0%, #FEF9C3 100%);
            border: 1.5px solid #FACC15;
            color: #854D0E !important;
            font-weight: 700;
            box-shadow: 0 0 10px rgba(250, 204, 21, 0.22);
        }}
        .api-status-badge.hybrid-ok {{
            background: linear-gradient(135deg, #EFF6FF 0%, #ECFEFF 100%);
            border: 1.5px solid #38BDF8;
            color: #0369A1 !important;
            font-weight: 700;
            box-shadow: 0 0 14px rgba(14, 165, 233, 0.28);
        }}
        .api-status-badge.error {{
            background-color: #FEF2F2;
            border: 1.5px solid #FCA5A5;
            color: #B91C1C !important;
            font-weight: 600;
        }}
        .rec-box {{
            background: linear-gradient(180deg, #FFFFFF 0%, #EFF6FF 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.42);
            border-radius: 11px;
            padding: 10px 12px;
            font-size: 0.8rem;
            line-height: 1.5;
            box-shadow: 0 3px 14px rgba(37, 99, 235, 0.12), 0 0 12px rgba(56, 189, 248, 0.16);
            margin: 8px 0;
        }}
        div.stButton > button[kind="primary"] {{
            background: linear-gradient(135deg, #1D4ED8 0%, #2563EB 48%, #0EA5E9 100%) !important;
            color: #FFFFFF !important;
            border: 1.5px solid #60A5FA !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            box-shadow: 0 4px 16px rgba(37, 99, 235, 0.42), 0 0 22px rgba(56, 189, 248, 0.36), inset 0 1px 1px rgba(255, 255, 255, 0.38) !important;
            transition: all 0.22s ease !important;
        }}
        div.stButton > button[kind="primary"]:hover {{
            background: linear-gradient(135deg, #2563EB 0%, #3B82F6 50%, #38BDF8 100%) !important;
            border-color: #93C5FD !important;
            box-shadow: 0 6px 22px rgba(37, 99, 235, 0.56), 0 0 28px rgba(56, 189, 248, 0.55) !important;
            transform: translateY(-1px);
        }}
        div.stButton > button[kind="primary"] p,
        div.stButton > button[kind="primary"] span {{
            color: #FFFFFF !important;
            text-shadow: 0 0 8px rgba(255, 255, 255, 0.35);
        }}
        div.stButton > button[kind="secondary"] {{
            background: linear-gradient(180deg, #FFFFFF 0%, #F1F7FF 100%) !important;
            color: #1E3A8A !important;
            border: 1.5px solid rgba(59, 130, 246, 0.34) !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 2px 10px rgba(37, 99, 235, 0.10), 0 0 10px rgba(56, 189, 248, 0.10) !important;
            transition: all 0.22s ease !important;
        }}
        div.stButton > button[kind="secondary"]:hover {{
            border-color: #3B82F6 !important;
            background: linear-gradient(180deg, #FFFFFF 0%, #E0F2FE 100%) !important;
            box-shadow: 0 4px 16px rgba(37, 99, 235, 0.24), 0 0 18px rgba(56, 189, 248, 0.34) !important;
            transform: translateY(-1px);
        }}
        div.stButton > button[kind="secondary"] p,
        div.stButton > button[kind="secondary"] span {{
            color: #1E3A8A !important;
        }}
        .st-key-btn_apply_rec button {{
            width: 100% !important;
            background: linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%) !important;
            color: #1D4ED8 !important;
            font-weight: 800 !important;
            border: 2px solid #2563EB !important;
            box-shadow: 0 0 16px rgba(37, 99, 235, 0.42), 0 0 22px rgba(56, 189, 248, 0.30) !important;
            border-radius: 10px !important;
            transition: all 0.22s ease !important;
        }}
        .st-key-btn_apply_rec button p,
        .st-key-btn_apply_rec button span {{
            color: #1D4ED8 !important;
            font-weight: 800 !important;
        }}
        .st-key-btn_apply_rec button:hover {{
            background: linear-gradient(135deg, #2563EB 0%, #0EA5E9 100%) !important;
            box-shadow: 0 0 22px rgba(37, 99, 235, 0.62), 0 0 30px rgba(56, 189, 248, 0.50) !important;
        }}
        .st-key-btn_apply_rec button:hover p,
        .st-key-btn_apply_rec button:hover span {{
            color: #FFFFFF !important;
        }}
        {toggle_css}
        {picto_css}
        .detail-grid-2x4 {{
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 11px;
            margin-top: 12px;
        }}
        .detail-metric-card {{
            position: relative;
            background: linear-gradient(180deg, #FFFFFF 0%, #F0F7FF 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.36);
            border-top: 3.5px solid #2563EB;
            border-radius: 13px;
            padding: 12px 14px;
            box-shadow: 0 4px 16px rgba(37, 99, 235, 0.14), 0 0 18px rgba(56, 189, 248, 0.22), inset 0 1px 0 rgba(255, 255, 255, 0.95);
            transition: all 0.22s ease;
        }}
        .detail-metric-card:hover {{
            border-color: #3B82F6;
            border-top-color: #0EA5E9;
            box-shadow: 0 6px 22px rgba(37, 99, 235, 0.26), 0 0 26px rgba(56, 189, 248, 0.42), inset 0 1px 0 #FFFFFF;
            transform: translateY(-2px);
        }}
        .detail-metric-label {{
            font-size: 0.74rem;
            font-weight: 700;
            color: #2563EB !important;
            margin-bottom: 5px;
        }}
        .detail-metric-value {{
            font-size: 0.94rem;
            font-weight: 800;
            color: #0F172A !important;
            word-break: keep-all;
            line-height: 1.38;
        }}
        .infra-badge-bar {{
            display: flex;
            flex-wrap: wrap;
            gap: 7px;
            margin: 6px 0 10px 0;
        }}
        .infra-badge {{
            display: inline-flex;
            align-items: center;
            gap: 6px;
            background: linear-gradient(180deg, #FFFFFF 0%, #EFF6FF 100%);
            border: 1.5px solid rgba(59, 130, 246, 0.32);
            border-radius: 999px;
            padding: 4px 11px;
            font-size: 0.76rem;
            font-weight: 700;
            color: #1E3A8A !important;
            box-shadow: 0 2px 10px rgba(37, 99, 235, 0.12), 0 0 10px rgba(56, 189, 248, 0.14);
        }}
        .infra-dot {{
            width: 9px;
            height: 9px;
            border-radius: 50%;
            display: inline-block;
            box-shadow: 0 0 6px rgba(37, 99, 235, 0.35);
        }}
        [data-testid="stPlotlyChart"] {{
            border-radius: 14px !important;
            border: 1.5px solid rgba(59, 130, 246, 0.34) !important;
            box-shadow: 0 4px 20px rgba(37, 99, 235, 0.14), 0 0 18px rgba(56, 189, 248, 0.18) !important;
            background-color: #FFFFFF !important;
            padding: 6px !important;
            margin-bottom: 14px !important;
            overflow: hidden !important;
        }}
        [data-testid="stSidebar"] [data-testid="stPlotlyChart"] {{
            padding: 4px !important;
            margin-bottom: 6px !important;
            box-shadow: 0 2px 10px rgba(37, 99, 235, 0.10) !important;
        }}
        [data-testid="stExpander"] {{
            background: linear-gradient(180deg, #FFFFFF 0%, #F0F7FF 100%) !important;
            border: 1.5px solid rgba(59, 130, 246, 0.36) !important;
            border-radius: 12px !important;
            box-shadow: 0 3px 14px rgba(37, 99, 235, 0.12), 0 0 14px rgba(56, 189, 248, 0.16) !important;
            margin-top: 6px !important;
            position: relative !important;
            z-index: 2 !important;
        }}
        [data-testid="stExpander"] summary {{
            font-weight: 700 !important;
            color: #1E3A8A !important;
        }}
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] {{
            border-radius: 10px !important;
            border-color: rgba(59, 130, 246, 0.35) !important;
            box-shadow: 0 1px 6px rgba(37, 99, 235, 0.08) !important;
        }}
        div[data-baseweb="select"] > div:focus-within,
        div[data-baseweb="input"]:focus-within {{
            border-color: #2563EB !important;
            box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25), 0 0 14px rgba(56, 189, 248, 0.35) !important;
        }}
        .empty-state-box {{
            background: linear-gradient(180deg, #FFFFFF 0%, #F0F7FF 100%);
            border: 1.5px dashed #3B82F6;
            border-radius: 14px;
            padding: 36px 20px;
            text-align: center;
            font-size: 0.98rem;
            font-weight: 700;
            color: #1E3A8A !important;
            box-shadow: 0 4px 18px rgba(37, 99, 235, 0.10);
            margin-top: 12px;
        }}
        .snowman-loader-wrap {{
            background: linear-gradient(180deg, #FFFFFF 0%, #EFF6FF 100%);
            border: 2px solid #60A5FA;
            border-radius: 16px;
            padding: 22px;
            text-align: center;
            box-shadow: 0 8px 26px rgba(37, 99, 235, 0.18), 0 0 22px rgba(56, 189, 248, 0.24);
            margin: 14px 0;
        }}
        {common_attrib_hide}
        </style>
        """

    st.markdown(theme_css, unsafe_allow_html=True)


def render_snowman_loader(
    placeholder: st.delta_generator.DeltaGenerator,
    message: str,
    is_dark: bool,
) -> None:
    safe_msg = html.escape(message)
    if is_dark:
        shadow_fill = "rgba(0, 229, 255, 0.25)"
        body_fill, stroke_col = "#0F1F3D", "#00E5FF"
        brim_col, hat_col = "#38BDF8", "#2563EB"
        eye_col, nose_col, mouth_col = "#67E8F9", "#00F0FF", "#BAE6FD"
        scarf_col, btn_col, arm_col = "#00E5FF", "#7DD3FC", "#7DD3FC"
        title_style = "font-weight:800; font-size:0.95rem; color:#67E8F9; text-shadow:0 0 10px rgba(0,229,255,0.55); margin-top:6px;"
        sub_style = "font-size:0.8rem; color:#93C5FD; margin-top:2px;"
    else:
        shadow_fill = "#DBEAFE"
        body_fill, stroke_col = "#F8FAFC", "#2563EB"
        brim_col, hat_col = "#1E293B", "#2563EB"
        eye_col, nose_col, mouth_col = "#0F172A", "#0EA5E9", "#0F172A"
        scarf_col, btn_col, arm_col = "#2563EB", "#1E293B", "#475569"
        title_style = "font-weight:700; font-size:0.94rem; color:#2563EB; margin-top:6px;"
        sub_style = "font-size:0.8rem; color:#64748B; margin-top:2px;"

    loader_html = (
        '<div class="snowman-loader-wrap">'
        '<svg class="snowman-svg" width="110" height="110" viewBox="0 0 120 120" fill="none" xmlns="http://www.w3.org/2000/svg">'
        f'<ellipse cx="60" cy="108" rx="34" ry="6" fill="{shadow_fill}"/>'
        f'<circle cx="60" cy="84" r="24" fill="{body_fill}" stroke="{stroke_col}" stroke-width="2.5"/>'
        f'<circle cx="60" cy="48" r="17" fill="{body_fill}" stroke="{stroke_col}" stroke-width="2.5"/>'
        f'<rect x="46" y="20" width="28" height="6" rx="3" fill="{brim_col}"/>'
        f'<rect x="50" y="8" width="20" height="14" rx="2" fill="{hat_col}"/>'
        f'<circle cx="54" cy="45" r="2.2" fill="{eye_col}"/>'
        f'<circle cx="66" cy="45" r="2.2" fill="{eye_col}"/>'
        f'<polygon points="60,48 71,51 60,53" fill="{nose_col}"/>'
        f'<path d="M54 55 Q60 60 66 55" stroke="{mouth_col}" stroke-width="2" stroke-linecap="round" fill="none"/>'
        f'<path d="M46 62 Q60 67 74 62" stroke="{scarf_col}" stroke-width="5" stroke-linecap="round"/>'
        f'<path d="M68 63 L73 78" stroke="{scarf_col}" stroke-width="4.5" stroke-linecap="round"/>'
        f'<circle cx="60" cy="76" r="2.3" fill="{btn_col}"/>'
        f'<circle cx="60" cy="87" r="2.3" fill="{btn_col}"/>'
        '<g class="snowman-arm-l">'
        f'<line x1="42" y1="68" x2="18" y2="52" stroke="{arm_col}" stroke-width="3" stroke-linecap="round"/>'
        f'<line x1="23" y1="55" x2="17" y2="45" stroke="{arm_col}" stroke-width="2.2" stroke-linecap="round"/>'
        '</g>'
        '<g class="snowman-arm-r">'
        f'<line x1="78" y1="68" x2="102" y2="52" stroke="{arm_col}" stroke-width="3" stroke-linecap="round"/>'
        f'<line x1="97" y1="55" x2="103" y2="45" stroke="{arm_col}" stroke-width="2.2" stroke-linecap="round"/>'
        '</g>'
        '</svg>'
        f'<div style="{title_style}">{safe_msg}</div>'
        f'<div style="{sub_style}">잠시만 기다려 주시면 분석 화면이 표시됩니다.</div>'
        '</div>'
    )
    placeholder.markdown(loader_html, unsafe_allow_html=True)


def _parse_sub_10000(expr: str) -> int:
    if not expr:
        return 0
    if expr.isdigit():
        return int(expr)
    digits = {
        "영": 0, "공": 0, "일": 1, "이": 2, "삼": 3, "사": 4,
        "오": 5, "육": 6, "륙": 6, "칠": 7, "팔": 8, "구": 9,
    }
    units = {"십": 10, "백": 100, "천": 1000}
    total = 0
    num_buf = ""
    current = 0
    for ch in expr:
        if ch.isdigit():
            num_buf += ch
        elif ch in digits:
            current = digits[ch]
        elif ch in units:
            if num_buf:
                current = int(num_buf)
                num_buf = ""
            total += (current if current > 0 else 1) * units[ch]
            current = 0
    if num_buf:
        current = int(num_buf)
    return total + current


def parse_korean_money_to_manwon(text: str) -> int:
    if not text:
        return 0
    cleaned = re.sub(r"[\s,원]", "", str(text))
    if not cleaned:
        return 0
    if cleaned.isdigit():
        return int(cleaned)
    total_manwon = 0
    if "조" in cleaned:
        jo_part, cleaned = cleaned.split("조", 1)
        total_manwon += _parse_sub_10000(jo_part or "일") * 100_000_000
    if "억" in cleaned:
        eok_part, cleaned = cleaned.split("억", 1)
        total_manwon += _parse_sub_10000(eok_part or "일") * 10_000
        if cleaned:
            cleaned = cleaned.replace("만", "")
            total_manwon += _parse_sub_10000(cleaned)
        return max(0, total_manwon)
    if "만" in cleaned:
        man_part = cleaned.split("만", 1)[0]
        total_manwon += _parse_sub_10000(man_part or "일")
        return max(0, total_manwon)
    return max(0, total_manwon + _parse_sub_10000(cleaned))


def _format_sub_10000_kor(num: int) -> str:
    if num <= 0:
        return ""
    kor_digits = ["", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"]
    units = [(1000, "천"), (100, "백"), (10, "십"), (1, "")]
    parts: List[str] = []
    rem = num
    for unit_val, unit_str in units:
        d = rem // unit_val
        rem %= unit_val
        if d > 0:
            if d == 1 and unit_val >= 10:
                parts.append(unit_str)
            else:
                parts.append(f"{kor_digits[d]}{unit_str}")
    return "".join(parts)


def format_manwon_to_korean(manwon: int) -> str:
    val = int(manwon or 0)
    if val <= 0:
        return ""
    eok = val // 10_000
    rem_man = val % 10_000
    chunks: List[str] = []
    if eok > 0:
        chunks.append(f"{_format_sub_10000_kor(eok)}억")
    if rem_man > 0:
        chunks.append(f"{_format_sub_10000_kor(rem_man)}만")
    return " ".join(chunks)


def get_default_filters() -> Dict:
    default = {
        "min_budget": 0,
        "max_budget": 0,
    }
    for k in AREA_KEYS + FLOOR_KEYS + AGE_KEYS:
        default[k] = False
    return default


def init_session_state() -> None:
    defaults = {
        "theme_mode": "light",
        "kakao_api_key": "",
        "vworld_api_key": "",
        "loaded_file_sig": None,
        "raw_parsed_df": None,
        "processed_df": None,
        "use_sample_data": False,
        "uploader_key_id": 0,
        "selected_user_type": None,
        "rec_applied_active": False,
        "min_budget_kor": "",
        "max_budget_kor": "",
        "min_budget_num": 0,
        "max_budget_num": 0,
        "applied_filters": get_default_filters(),
        "selected_gugun": None,
        "selected_price_bin": None,
        "detail_mode": False,
        "selected_apt_record": None,
        "prev_selected_rows": [],
        "map_key_id": 0,
        "detail_map_key_id": 0,
        "table_key_id": 0,
        "hist_key_id": 0,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v
    for ck in AREA_KEYS + FLOOR_KEYS + AGE_KEYS:
        if ck not in st.session_state:
            st.session_state[ck] = False


def cb_load_sample_data() -> None:
    st.session_state.use_sample_data = True
    st.session_state.uploader_key_id += 1


def cb_toggle_theme() -> None:
    st.session_state.theme_mode = "light" if st.session_state.theme_mode == "dark" else "dark"
    st.session_state.map_key_id += 1
    st.session_state.detail_map_key_id += 1
    st.session_state.hist_key_id += 1


def cb_select_user_type(u_type: str) -> None:
    if st.session_state.selected_user_type == u_type:
        st.session_state.selected_user_type = None
    else:
        st.session_state.selected_user_type = u_type
    st.session_state.rec_applied_active = False


def cb_apply_recommendation() -> None:
    u_type = st.session_state.selected_user_type
    if not u_type or u_type not in USER_TYPES:
        return
    spec = USER_TYPES[u_type]
    for k in AREA_KEYS:
        st.session_state[k] = k in spec["areas"]
    for k in FLOOR_KEYS:
        st.session_state[k] = k in spec["floors"]
    for k in AGE_KEYS:
        st.session_state[k] = k in spec["ages"]
    st.session_state.rec_applied_active = True


def cb_sync_min_from_kor() -> None:
    st.session_state.min_budget_num = parse_korean_money_to_manwon(st.session_state.min_budget_kor)


def cb_sync_max_from_kor() -> None:
    st.session_state.max_budget_num = parse_korean_money_to_manwon(st.session_state.max_budget_kor)


def cb_sync_min_from_num() -> None:
    st.session_state.min_budget_kor = format_manwon_to_korean(st.session_state.min_budget_num)


def cb_sync_max_from_num() -> None:
    st.session_state.max_budget_kor = format_manwon_to_korean(st.session_state.max_budget_num)


def cb_execute_search() -> None:
    snapshot = {
        "min_budget": int(st.session_state.min_budget_num or 0),
        "max_budget": int(st.session_state.max_budget_num or 0),
    }
    for k in AREA_KEYS + FLOOR_KEYS + AGE_KEYS:
        snapshot[k] = bool(st.session_state[k])
    st.session_state.applied_filters = snapshot
    st.session_state.selected_gugun = None
    st.session_state.selected_price_bin = None
    st.session_state.detail_mode = False
    st.session_state.selected_apt_record = None
    st.session_state.prev_selected_rows = []
    st.session_state.map_key_id += 1
    st.session_state.table_key_id += 1
    st.session_state.hist_key_id += 1


def cb_reset_filters() -> None:
    st.session_state.selected_user_type = None
    st.session_state.rec_applied_active = False
    st.session_state.min_budget_kor = ""
    st.session_state.max_budget_kor = ""
    st.session_state.min_budget_num = 0
    st.session_state.max_budget_num = 0
    for k in AREA_KEYS + FLOOR_KEYS + AGE_KEYS:
        st.session_state[k] = False
    st.session_state.applied_filters = get_default_filters()
    st.session_state.selected_gugun = None
    st.session_state.selected_price_bin = None
    st.session_state.detail_mode = False
    st.session_state.selected_apt_record = None
    st.session_state.prev_selected_rows = []
    st.session_state.map_key_id += 1
    st.session_state.table_key_id += 1
    st.session_state.hist_key_id += 1


def cb_return_overview() -> None:
    st.session_state.detail_mode = False
    st.session_state.selected_apt_record = None
    st.session_state.prev_selected_rows = []
    st.session_state.table_key_id += 1
    st.session_state.map_key_id += 1


@st.cache_data(show_spinner=False, ttl=600)
def verify_kakao_api_key(kakao_api_key: str) -> Tuple[bool, str]:
    key = (kakao_api_key or "").strip()
    if not key:
        return False, ""
    try:
        resp = requests.get(
            KAKAO_ADDRESS_URL,
            headers={"Authorization": f"KakaoAK {key}"},
            params={"query": "부산광역시 연제구 중앙대로 1001"},
            timeout=3.0,
        )
        if resp.status_code == 200:
            return True, "카카오 Local API 연동 정상"
        if resp.status_code == 401:
            return False, "인증 실패 (HTTP 401): REST API 키가 맞는지 확인해 주세요."
        if resp.status_code == 403:
            return False, "권한 오류 (HTTP 403): Kakao Developers에서 '카카오맵' API를 ON으로 활성화해 주세요."
        return False, f"카카오 API 응답 오류 (HTTP {resp.status_code})"
    except Exception as exc:
        return False, f"카카오 API 연결 확인 실패: {exc}"


@st.cache_data(show_spinner=False, ttl=600)
def verify_vworld_api_key(vworld_api_key: str) -> Tuple[bool, bool, str]:
    key = (vworld_api_key or "").strip()
    if not key:
        return False, False, ""

    geocode_ok = False
    wmts_ok = False
    try:
        r_geo = requests.get(
            VWORLD_GEOCODE_URL,
            params={
                "service": "address",
                "request": "getcoord",
                "crs": "epsg:4326",
                "address": "부산광역시 연제구 중앙대로 1001",
                "format": "json",
                "type": "road",
                "key": key,
            },
            timeout=3.0,
        )
        if r_geo.status_code == 200:
            geocode_ok = r_geo.json().get("response", {}).get("status") == "OK"
    except Exception:
        geocode_ok = False

    try:
        r_tile = requests.get(
            f"https://api.vworld.kr/req/wmts/1.0.0/{key}/Base/12/1651/3516.png",
            timeout=2.5,
        )
        wmts_ok = r_tile.status_code == 200 and "image" in r_tile.headers.get("Content-Type", "").lower()
    except Exception:
        wmts_ok = False

    if geocode_ok and wmts_ok:
        return True, True, "브이월드 API 연동 정상 (보조 좌표·인프라 병합 + 한글 지도 타일 활성화)"
    if geocode_ok:
        return True, False, "브이월드 지오코딩·인프라 연동 정상 (WMTS 타일은 Carto 지도로 자동 대체)"
    if wmts_ok:
        return False, True, "브이월드 한글 지도 타일 활성화됨 (주소 API 응답 점검 필요)"
    return False, False, "브이월드 인증키 확인 실패: 발급 키 상태 및 허용 도메인을 확인해 주세요."


@st.cache_data(show_spinner=False)
def load_and_preprocess_excel(file_bytes: bytes) -> pd.DataFrame:
    preview = pd.read_excel(io.BytesIO(file_bytes), header=None, nrows=25)
    header_idx = 0
    for idx, row in preview.iterrows():
        vals = [str(v).strip() for v in row.values if pd.notna(v)]
        if "시군구" in vals and any("거래금액" in v for v in vals):
            header_idx = int(idx)
            break

    raw_df = pd.read_excel(io.BytesIO(file_bytes), header=header_idx)
    raw_df.columns = [str(c).strip() for c in raw_df.columns]

    if "거래유형" in raw_df.columns:
        raw_df = raw_df[raw_df["거래유형"].astype(str).str.strip() != "직거래"].copy()

    if "해제사유발생일" in raw_df.columns:
        cancel_col = (
            raw_df["해제사유발생일"]
            .astype(str)
            .str.strip()
            .replace({"nan": "", "None": "", "-": ""})
        )
        raw_df = raw_df[cancel_col == ""].copy()

    col_apt = "단지명" if "단지명" in raw_df.columns else ("아파트" if "아파트" in raw_df.columns else None)
    col_area = next((c for c in raw_df.columns if "전용면적" in c), None)
    col_price = next((c for c in raw_df.columns if "거래금액" in c), None)
    col_floor = "층" if "층" in raw_df.columns else None
    col_year = "건축년도" if "건축년도" in raw_df.columns else ("건축연도" if "건축연도" in raw_df.columns else None)

    if not all([col_apt, col_area, col_price, "시군구" in raw_df.columns]):
        raise ValueError("국토교통부 아파트 매매 실거래가 표준 컬럼(시군구, 단지명, 전용면적, 거래금액)을 확인할 수 없습니다.")

    df = pd.DataFrame()
    df["시군구원문"] = raw_df["시군구"].astype(str).str.strip()

    def extract_gugun_dong(sigungu: str) -> Tuple[str, str]:
        tokens = sigungu.split()
        gugun = ""
        dong = ""
        for i, tok in enumerate(tokens):
            if tok in BUSAN_GUGUN_INFO:
                gugun = tok
                if i + 1 < len(tokens):
                    dong = tokens[i + 1]
                break
        if not gugun and len(tokens) >= 2:
            gugun = tokens[1]
            dong = tokens[2] if len(tokens) >= 3 else ""
        return gugun, dong

    parsed_loc = df["시군구원문"].apply(extract_gugun_dong)
    df["구군"] = [p[0] for p in parsed_loc]
    df["법정동"] = [p[1] for p in parsed_loc]

    df["단지명"] = raw_df[col_apt].astype(str).str.strip()
    df["전용면적"] = pd.to_numeric(raw_df[col_area], errors="coerce")
    df["거래금액"] = (
        raw_df[col_price]
        .astype(str)
        .str.replace(",", "", regex=False)
        .str.strip()
        .pipe(pd.to_numeric, errors="coerce")
    )
    df["층"] = pd.to_numeric(raw_df[col_floor], errors="coerce").fillna(1).astype(int) if col_floor else 1
    df["건축년도"] = pd.to_numeric(raw_df[col_year], errors="coerce").fillna(2000).astype(int) if col_year else 2000

    if "계약년월" in raw_df.columns and "계약일" in raw_df.columns:
        ym = raw_df["계약년월"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        day_raw = (
            raw_df["계약일"]
            .astype(str)
            .str.strip()
            .str.replace(r"\.0$", "", regex=True)
            .str.extract(r"(\d+)")[0]
            .fillna("1")
            .str.zfill(2)
        )
        df["계약날짜"] = ym.str.slice(0, 4) + "-" + ym.str.slice(4, 6) + "-" + day_raw
    elif "계약날짜" in raw_df.columns:
        df["계약날짜"] = raw_df["계약날짜"].astype(str).str.strip()
    else:
        df["계약날짜"] = "2026-01-01"

    road_series = (
        raw_df["도로명"].astype(str).str.strip().replace({"nan": "", "None": "", "-": ""})
        if "도로명" in raw_df.columns
        else pd.Series([""] * len(raw_df), index=raw_df.index)
    )
    bunji_series = (
        raw_df["번지"].astype(str).str.strip().replace({"nan": "", "None": "", "-": ""})
        if "번지" in raw_df.columns
        else pd.Series([""] * len(raw_df), index=raw_df.index)
    )

    df["도로명주소"] = [
        f"부산광역시 {g} {r}".strip() if r else ""
        for g, r in zip(df["구군"], road_series)
    ]
    df["지번주소"] = [
        f"{s} {b}".strip()
        for s, b in zip(df["시군구원문"], bunji_series)
    ]
    df["소재지"] = [
        f"{s} ({r})" if r else f"{s} {b}".strip()
        for s, r, b in zip(df["시군구원문"], road_series, bunji_series)
    ]

    df = df.dropna(subset=["전용면적", "거래금액"]).copy()
    df = df[(df["전용면적"] > 0) & (df["거래금액"] > 0)].copy()
    df["거래금액"] = df["거래금액"].round().astype(int)
    df["전용평수"] = df["전용면적"] / 3.305785
    df["평당가격"] = (df["거래금액"] / df["전용평수"]).round().astype(int)
    df["공급평형"] = (df["전용면적"] / 2.48).round().astype(int).clip(lower=8)
    df["평형표시"] = [
        f"{py}평형 (전용 {ar:.2f}㎡)" for py, ar in zip(df["공급평형"], df["전용면적"])
    ]

    return df.reset_index(drop=True)


def _fallback_busan_coord(gugun: str, dong: str, key_str: str) -> Tuple[float, float]:
    base_lat, base_lon = BUSAN_DONG_COORDS.get(
        dong,
        BUSAN_GUGUN_INFO.get(gugun, {"coords": (35.1796, 129.0756)})["coords"],
    )
    digest = hashlib.md5(key_str.encode("utf-8")).hexdigest()
    d_lat = ((int(digest[:4], 16) / 65535.0) - 0.5) * 0.008
    d_lon = ((int(digest[4:8], 16) / 65535.0) - 0.5) * 0.008
    return round(base_lat + d_lat, 6), round(base_lon + d_lon, 6)


def fetch_kakao_coord(
    road_addr: str,
    parcel_addr: str,
    gugun: str,
    dong: str,
    apt_name: str,
    kakao_api_key: str,
) -> Optional[Tuple[float, float]]:
    if not kakao_api_key:
        return None
    headers = {"Authorization": f"KakaoAK {kakao_api_key}"}

    for addr_query in [road_addr, parcel_addr]:
        if not addr_query:
            continue
        try:
            resp = requests.get(
                KAKAO_ADDRESS_URL,
                headers=headers,
                params={"query": addr_query, "size": 3},
                timeout=3.0,
            )
            if resp.status_code == 200:
                docs = resp.json().get("documents", [])
                if docs:
                    lat = float(docs[0].get("y", 0))
                    lon = float(docs[0].get("x", 0))
                    if 34.85 <= lat <= 35.55 and 128.65 <= lon <= 129.45:
                        return round(lat, 6), round(lon, 6)
        except Exception:
            continue

    kw_query = f"부산 {gugun} {dong} {apt_name}".strip()
    if kw_query:
        try:
            resp = requests.get(
                KAKAO_KEYWORD_URL,
                headers=headers,
                params={"query": kw_query, "size": 3},
                timeout=3.0,
            )
            if resp.status_code == 200:
                docs = resp.json().get("documents", [])
                if docs:
                    lat = float(docs[0].get("y", 0))
                    lon = float(docs[0].get("x", 0))
                    if 34.85 <= lat <= 35.55 and 128.65 <= lon <= 129.45:
                        return round(lat, 6), round(lon, 6)
        except Exception:
            pass
    return None


def fetch_vworld_coord(road_addr: str, parcel_addr: str, api_key: str) -> Optional[Tuple[float, float]]:
    if not api_key:
        return None

    queries: List[Tuple[str, str]] = []
    if road_addr:
        queries.append(("road", road_addr))
    if parcel_addr:
        queries.append(("parcel", parcel_addr))

    for addr_type, addr_text in queries:
        params = {
            "service": "address",
            "request": "getcoord",
            "crs": "epsg:4326",
            "address": addr_text,
            "format": "json",
            "type": addr_type,
            "key": api_key,
        }
        try:
            response = requests.get(VWORLD_GEOCODE_URL, params=params, timeout=3.0)
            if response.status_code == 200:
                payload = response.json()
                resp_obj = payload.get("response", {})
                if resp_obj.get("status") == "OK":
                    point = resp_obj.get("result", {}).get("point", {})
                    lon = float(point.get("x", 0))
                    lat = float(point.get("y", 0))
                    if 34.85 <= lat <= 35.55 and 128.65 <= lon <= 129.45:
                        return round(lat, 6), round(lon, 6)
        except Exception:
            continue
    return None


def _geocode_single_record(
    road_addr: str,
    parcel_addr: str,
    gugun: str,
    dong: str,
    apt_name: str,
    kakao_key: str,
    vworld_key: str,
) -> Optional[Tuple[float, float]]:
    if kakao_key:
        coord = fetch_kakao_coord(road_addr, parcel_addr, gugun, dong, apt_name, kakao_key)
        if coord is not None:
            return coord
    if vworld_key:
        coord = fetch_vworld_coord(road_addr, parcel_addr, vworld_key)
        if coord is not None:
            return coord
    return None


@st.cache_data(show_spinner=False)
def geocode_unique_addresses(
    unique_df: pd.DataFrame,
    kakao_api_key: str,
    vworld_api_key: str,
) -> Dict[str, Tuple[float, float]]:
    clean_kakao = (kakao_api_key or "").strip()
    clean_vworld = (vworld_api_key or "").strip()

    local_cache: Dict[str, List[float]] = {}
    if os.path.exists(CACHE_FILE_PATH):
        try:
            with open(CACHE_FILE_PATH, "r", encoding="utf-8") as f:
                local_cache = json.load(f)
        except Exception:
            local_cache = {}

    result_map: Dict[str, Tuple[float, float]] = {}
    missing_rows: List[Tuple[str, str, str, str, str, str]] = []

    for row in unique_df.itertuples(index=False):
        addr_key = f"{row.도로명주소}|{row.지번주소}|{row.단지명}"
        if addr_key in local_cache and len(local_cache[addr_key]) == 2:
            c_lat, c_lon = float(local_cache[addr_key][0]), float(local_cache[addr_key][1])
            if 34.85 <= c_lat <= 35.55 and 128.65 <= c_lon <= 129.45:
                result_map[addr_key] = (c_lat, c_lon)
                continue
        missing_rows.append((addr_key, row.도로명주소, row.지번주소, row.구군, row.법정동, row.단지명))

    if missing_rows:
        if clean_kakao or clean_vworld:
            cache_updated = False
            with ThreadPoolExecutor(max_workers=12) as executor:
                future_map = {
                    executor.submit(
                        _geocode_single_record,
                        r_addr,
                        p_addr,
                        gugun,
                        dong,
                        apt_name,
                        clean_kakao,
                        clean_vworld,
                    ): (addr_key, gugun, dong)
                    for addr_key, r_addr, p_addr, gugun, dong, apt_name in missing_rows
                }
                for fut in as_completed(future_map):
                    addr_key, gugun, dong = future_map[fut]
                    try:
                        coord = fut.result()
                    except Exception:
                        coord = None

                    if coord is not None:
                        digest = hashlib.md5(addr_key.encode("utf-8")).hexdigest()
                        tiny_lat = ((int(digest[:3], 16) / 4095.0) - 0.5) * 0.00012
                        tiny_lon = ((int(digest[3:6], 16) / 4095.0) - 0.5) * 0.00012
                        final_coord = (round(coord[0] + tiny_lat, 6), round(coord[1] + tiny_lon, 6))
                        result_map[addr_key] = final_coord
                        local_cache[addr_key] = [final_coord[0], final_coord[1]]
                        cache_updated = True
                    else:
                        result_map[addr_key] = _fallback_busan_coord(gugun, dong, addr_key)

            if cache_updated:
                try:
                    with open(CACHE_FILE_PATH, "w", encoding="utf-8") as f:
                        json.dump(local_cache, f, ensure_ascii=False)
                except Exception:
                    pass
        else:
            for addr_key, _, _, gugun, dong, _ in missing_rows:
                result_map[addr_key] = _fallback_busan_coord(gugun, dong, addr_key)

    return result_map


def attach_coordinates(df: pd.DataFrame, kakao_api_key: str, vworld_api_key: str) -> pd.DataFrame:
    out = df.copy()
    out["_addr_key"] = out["도로명주소"] + "|" + out["지번주소"] + "|" + out["단지명"]
    unique_sub = (
        out[["도로명주소", "지번주소", "단지명", "구군", "법정동"]]
        .drop_duplicates()
        .reset_index(drop=True)
    )
    coord_map = geocode_unique_addresses(unique_sub, kakao_api_key, vworld_api_key)
    out["위도"] = pd.to_numeric(out["_addr_key"].map(lambda k: coord_map[k][0]), errors="coerce").fillna(35.1796)
    out["경도"] = pd.to_numeric(out["_addr_key"].map(lambda k: coord_map[k][1]), errors="coerce").fillna(129.0756)
    return out.drop(columns=["_addr_key"])


def _haversine_meters(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * r * math.atan2(math.sqrt(a), math.sqrt(max(0.0, 1.0 - a)))


def _strip_tags(text: str) -> str:
    return re.sub(r"<[^>]+>", "", str(text or "")).strip()


def _query_kakao_category(
    cat_code: str,
    target_cat: str,
    lat: float,
    lon: float,
    radius_m: int,
    kakao_api_key: str,
    max_pages: int = 2,
) -> List[Dict]:
    if not kakao_api_key:
        return []
    headers = {"Authorization": f"KakaoAK {kakao_api_key}"}
    results: List[Dict] = []

    for page in range(1, max_pages + 1):
        params = {
            "category_group_code": cat_code,
            "x": f"{lon:.6f}",
            "y": f"{lat:.6f}",
            "radius": int(radius_m),
            "sort": "distance",
            "size": 15,
            "page": page,
        }
        try:
            resp = requests.get(KAKAO_CATEGORY_URL, headers=headers, params=params, timeout=3.5)
            if resp.status_code != 200:
                break
            data = resp.json()
            docs = data.get("documents", [])
            for doc in docs:
                name = str(doc.get("place_name", "")).strip()
                cat_detail = str(doc.get("category_name", "")).strip()
                addr = str(doc.get("road_address_name") or doc.get("address_name") or "").strip()
                p_lat = float(doc.get("y", 0))
                p_lon = float(doc.get("x", 0))
                if not name or p_lat == 0 or p_lon == 0:
                    continue

                if target_cat == "병원":
                    if any(ex in name or ex in cat_detail for ex in ["동물", "장례", "요양원"]):
                        continue
                elif target_cat == "초·중·고·대학교":
                    if any(ex in name or ex in cat_detail for ex in ["어린이집", "유치원", "학원", "교습"]):
                        continue
                elif target_cat == "은행":
                    if "ATM" in name.upper() or "365" in name:
                        continue

                dist_raw = doc.get("distance")
                dist_val = int(dist_raw) if (dist_raw and str(dist_raw).isdigit()) else int(
                    round(_haversine_meters(lat, lon, p_lat, p_lon))
                )
                results.append(
                    {
                        "category": target_cat,
                        "name": name,
                        "address": addr,
                        "source": "카카오",
                        "lat": p_lat,
                        "lon": p_lon,
                        "dist_m": dist_val,
                    }
                )
            if data.get("meta", {}).get("is_end", True):
                break
        except Exception:
            break
    return results


def _query_kakao_keyword_pois(
    keyword: str,
    target_cat: str,
    lat: float,
    lon: float,
    radius_m: int,
    kakao_api_key: str,
    max_pages: int = 2,
) -> List[Dict]:
    if not kakao_api_key:
        return []
    headers = {"Authorization": f"KakaoAK {kakao_api_key}"}
    results: List[Dict] = []

    for page in range(1, max_pages + 1):
        params = {
            "query": keyword,
            "x": f"{lon:.6f}",
            "y": f"{lat:.6f}",
            "radius": int(radius_m),
            "sort": "distance",
            "size": 15,
            "page": page,
        }
        try:
            resp = requests.get(KAKAO_KEYWORD_URL, headers=headers, params=params, timeout=3.5)
            if resp.status_code != 200:
                break
            data = resp.json()
            docs = data.get("documents", [])
            for doc in docs:
                name = str(doc.get("place_name", "")).strip()
                cat_detail = str(doc.get("category_name", "")).strip()
                addr = str(doc.get("road_address_name") or doc.get("address_name") or "").strip()
                p_lat = float(doc.get("y", 0))
                p_lon = float(doc.get("x", 0))
                if not name or p_lat == 0 or p_lon == 0:
                    continue

                if target_cat == "버스정류장":
                    if not any(k in cat_detail or k in name for k in ["버스", "정류장", "정류소", "환승"]):
                        continue
                elif target_cat == "역":
                    if not any(k in cat_detail for k in ["지하철", "전철", "철도", "기차역", "도시철도"]):
                        continue

                dist_raw = doc.get("distance")
                dist_val = int(dist_raw) if (dist_raw and str(dist_raw).isdigit()) else int(
                    round(_haversine_meters(lat, lon, p_lat, p_lon))
                )
                results.append(
                    {
                        "category": target_cat,
                        "name": name,
                        "address": addr,
                        "source": "카카오",
                        "lat": p_lat,
                        "lon": p_lon,
                        "dist_m": dist_val,
                    }
                )
            if data.get("meta", {}).get("is_end", True):
                break
        except Exception:
            break
    return results


def _query_vworld_single_category(
    query_kw: str,
    target_cat: str,
    bbox_str: str,
    api_key: str,
) -> List[Dict]:
    if not api_key:
        return []
    params = {
        "service": "search",
        "request": "search",
        "version": "2.0",
        "crs": "EPSG:4326",
        "bbox": bbox_str,
        "size": "40",
        "page": "1",
        "query": query_kw,
        "type": "place",
        "format": "json",
        "key": api_key,
    }
    found: List[Dict] = []
    try:
        resp = requests.get(VWORLD_SEARCH_URL, params=params, timeout=3.0)
        if resp.status_code != 200:
            return []
        payload = resp.json().get("response", {})
        if payload.get("status") != "OK":
            return []
        items = payload.get("result", {}).get("items", [])
        for it in items:
            title = _strip_tags(it.get("title", ""))
            cat_str = _strip_tags(it.get("category", ""))
            addr_obj = it.get("address", {}) or {}
            addr = _strip_tags(addr_obj.get("road") or addr_obj.get("parcel") or "")
            pt = it.get("point", {})
            p_lon = float(pt.get("x", 0))
            p_lat = float(pt.get("y", 0))
            if not title or p_lat == 0 or p_lon == 0:
                continue
            if "주차장" in title or "주차장" in cat_str:
                continue

            if target_cat == "병원":
                if any(ex in title or ex in cat_str for ex in ["동물", "약국", "장례", "요양원"]):
                    continue
                if not any(k in cat_str or k in title for k in ["병원", "의원", "치과", "한의원", "메디컬", "보건"]):
                    continue
            elif target_cat == "초·중·고·대학교":
                if any(ex in title or ex in cat_str for ex in ["학원", "교습", "어린이집", "유치원", "독서실", "동창회"]):
                    continue
                if not any(k in title or k in cat_str for k in ["초등학교", "중학교", "고등학교", "대학교", "대학"]):
                    continue
            elif target_cat == "은행":
                if any(ex in title for ex in ["주차", "사택", "ATM", "365"]):
                    continue
                if not any(k in cat_str or k in title for k in ["은행", "농협", "수협", "신협", "새마을금고", "우체국"]):
                    continue
            elif target_cat == "편의점":
                if not any(k in cat_str or k in title.upper() for k in ["편의점", "GS25", "CU", "세븐일레븐", "이마트24", "미니스톱", "씨유"]):
                    continue
            elif target_cat == "버스정류장":
                if not any(k in cat_str or k in title for k in ["버스", "정류장", "정류소"]):
                    continue
            elif target_cat == "역":
                if any(ex in title or ex in cat_str for ex in ["부동산", "약국", "식당", "역전"]):
                    continue
                if not any(k in cat_str for k in ["지하철", "전철", "철도", "기차", "도시철도"]):
                    if not (title.endswith("역") and ("호선" in cat_str or "교통" in cat_str)):
                        continue

            found.append(
                {
                    "category": target_cat,
                    "name": title,
                    "address": addr,
                    "source": "브이월드",
                    "lat": p_lat,
                    "lon": p_lon,
                }
            )
    except Exception:
        return []
    return found


def _query_overpass_pois(lat: float, lon: float, radius_m: int) -> List[Dict]:
    ql = f"""
    [out:json][timeout:6];
    (
      node["amenity"~"^(hospital|clinic|doctors)$"](around:{radius_m},{lat},{lon});
      way["amenity"~"^(hospital|clinic|doctors)$"](around:{radius_m},{lat},{lon});
      node["amenity"~"^(school|university|college)$"](around:{radius_m},{lat},{lon});
      way["amenity"~"^(school|university|college)$"](around:{radius_m},{lat},{lon});
      node["amenity"="bank"](around:{radius_m},{lat},{lon});
      way["amenity"="bank"](around:{radius_m},{lat},{lon});
      node["shop"="convenience"](around:{radius_m},{lat},{lon});
      way["shop"="convenience"](around:{radius_m},{lat},{lon});
      node["highway"="bus_stop"](around:{radius_m},{lat},{lon});
      node["public_transport"="platform"]["bus"="yes"](around:{radius_m},{lat},{lon});
      node["railway"~"^(station|subway_entrance|halt)$"](around:{radius_m},{lat},{lon});
      way["railway"~"^(station|halt)$"](around:{radius_m},{lat},{lon});
    );
    out center;
    """
    elements = []
    for url in OVERPASS_URLS:
        try:
            resp = requests.post(url, data={"data": ql}, timeout=6.0)
            if resp.status_code == 200:
                elements = resp.json().get("elements", [])
                break
        except Exception:
            continue

    results: List[Dict] = []
    for el in elements:
        tags = el.get("tags", {})
        p_lat = el.get("lat") or el.get("center", {}).get("lat")
        p_lon = el.get("lon") or el.get("center", {}).get("lon")
        if p_lat is None or p_lon is None:
            continue
        name = str(tags.get("name:ko") or tags.get("name") or "").strip()
        amenity = tags.get("amenity", "")
        shop = tags.get("shop", "")
        highway = tags.get("highway", "")
        pub_trans = tags.get("public_transport", "")
        railway = tags.get("railway", "")

        cat = ""
        default_name = ""
        if railway in ("station", "subway_entrance", "halt"):
            cat = "역"
            if railway == "subway_entrance":
                ref = tags.get("ref", "")
                default_name = f"{name} 출구" if name else (f"도시철도 {ref}번 출구" if ref else "도시철도 출구")
            else:
                default_name = "철도·도시철도역"
        elif amenity in ("school", "university", "college"):
            cat = "초·중·고·대학교"
            default_name = "학교"
        elif amenity in ("hospital", "clinic", "doctors"):
            cat = "병원"
            default_name = "병·의원"
        elif amenity == "bank":
            cat = "은행"
            default_name = tags.get("brand", "은행")
        elif shop == "convenience":
            cat = "편의점"
            default_name = tags.get("brand", "편의점")
        elif highway == "bus_stop" or pub_trans == "platform":
            cat = "버스정류장"
            default_name = "버스정류장"

        if cat:
            final_name = name if name else default_name
            results.append(
                {
                    "category": cat,
                    "name": final_name,
                    "address": "",
                    "source": "OSM",
                    "lat": float(p_lat),
                    "lon": float(p_lon),
                }
            )
    return results


@st.cache_data(show_spinner=False, ttl=3600)
def fetch_nearby_infrastructure(
    lat: float,
    lon: float,
    kakao_api_key: str,
    vworld_api_key: str,
    radius_m: int = 650,
) -> pd.DataFrame:
    clean_kakao = (kakao_api_key or "").strip()
    clean_vworld = (vworld_api_key or "").strip()
    raw_pois: List[Dict] = []

    d_lat = radius_m / 111320.0
    d_lon = radius_m / (111320.0 * max(math.cos(math.radians(lat)), 0.2))
    bbox_str = f"{lon - d_lon:.6f},{lat - d_lat:.6f},{lon + d_lon:.6f},{lat + d_lat:.6f}"

    if clean_kakao or clean_vworld:
        with ThreadPoolExecutor(max_workers=16) as executor:
            futures = []
            if clean_kakao:
                kakao_cat_tasks = [
                    ("SW8", "역"),
                    ("SC4", "초·중·고·대학교"),
                    ("HP8", "병원"),
                    ("BK9", "은행"),
                    ("CS2", "편의점"),
                ]
                kakao_kw_tasks = [
                    ("버스정류장", "버스정류장"),
                    ("기차역", "역"),
                ]
                for code, t_cat in kakao_cat_tasks:
                    futures.append(
                        executor.submit(_query_kakao_category, code, t_cat, lat, lon, radius_m, clean_kakao, 2)
                    )
                for kw, t_cat in kakao_kw_tasks:
                    futures.append(
                        executor.submit(_query_kakao_keyword_pois, kw, t_cat, lat, lon, radius_m, clean_kakao, 2)
                    )

            if clean_vworld:
                vworld_tasks = [
                    ("병원", "병원"),
                    ("의원", "병원"),
                    ("초등학교", "초·중·고·대학교"),
                    ("중학교", "초·중·고·대학교"),
                    ("고등학교", "초·중·고·대학교"),
                    ("대학교", "초·중·고·대학교"),
                    ("은행", "은행"),
                    ("편의점", "편의점"),
                    ("버스정류장", "버스정류장"),
                    ("지하철역", "역"),
                ]
                for kw, t_cat in vworld_tasks:
                    futures.append(
                        executor.submit(_query_vworld_single_category, kw, t_cat, bbox_str, clean_vworld)
                    )

            for fut in as_completed(futures):
                try:
                    raw_pois.extend(fut.result())
                except Exception:
                    continue

    if not raw_pois:
        try:
            raw_pois.extend(_query_overpass_pois(lat, lon, radius_m))
        except Exception:
            pass

    empty_cols = ["category", "name", "address", "source", "lat", "lon", "dist_m"]
    if not raw_pois:
        return pd.DataFrame(columns=empty_cols)

    source_rank = {"카카오": 0, "브이월드": 1, "OSM": 2}
    raw_pois.sort(key=lambda x: source_rank.get(x.get("source", "OSM"), 9))

    deduped: List[Dict] = []
    for item in raw_pois:
        dist = item.get("dist_m")
        if dist is None:
            dist = int(round(_haversine_meters(lat, lon, item["lat"], item["lon"])))
        if dist > radius_m:
            continue
        item_with_dist = {
            "category": item["category"],
            "name": item["name"],
            "address": item.get("address", ""),
            "source": item.get("source", "OSM"),
            "lat": round(float(item["lat"]), 6),
            "lon": round(float(item["lon"]), 6),
            "dist_m": int(dist),
        }
        is_dup = False
        for existing in deduped:
            if existing["category"] == item_with_dist["category"]:
                between = _haversine_meters(
                    existing["lat"], existing["lon"], item_with_dist["lat"], item_with_dist["lon"]
                )
                norm_a = re.sub(r"\s+", "", existing["name"])
                norm_b = re.sub(r"\s+", "", item_with_dist["name"])
                if between < 22.0 or norm_a == norm_b:
                    if item_with_dist["source"] not in existing["source"]:
                        existing["source"] = f"{existing['source']}+{item_with_dist['source']}"
                    if not existing["address"] and item_with_dist["address"]:
                        existing["address"] = item_with_dist["address"]
                    if len(item_with_dist["name"]) > len(existing["name"]) and existing["name"] in ("버스정류장", "편의점", "은행", "병·의원"):
                        existing["name"] = item_with_dist["name"]
                    is_dup = True
                    break
        if not is_dup:
            deduped.append(item_with_dist)

    poi_df = pd.DataFrame(deduped)
    if poi_df.empty:
        return pd.DataFrame(columns=empty_cols)

    poi_df = poi_df.sort_values("dist_m", ascending=True).reset_index(drop=True)
    capped_frames = []
    limits = {"역": 15, "초·중·고·대학교": 20, "병원": 25, "은행": 20, "편의점": 25, "버스정류장": 30}
    for cat_name, grp in poi_df.groupby("category", sort=False):
        capped_frames.append(grp.head(limits.get(cat_name, 25)))
    return pd.concat(capped_frames, ignore_index=True) if capped_frames else poi_df


def filter_dataframe(
    df: pd.DataFrame,
    filters: Dict,
    selected_gugun: Optional[str] = None,
    selected_price_bin: Optional[Tuple[int, int]] = None,
) -> pd.DataFrame:
    mask = pd.Series(True, index=df.index)

    min_b = int(filters.get("min_budget", 0) or 0)
    max_b = int(filters.get("max_budget", 0) or 0)
    if min_b > 0:
        mask &= df["거래금액"] >= min_b
    if max_b > 0:
        mask &= df["거래금액"] <= max_b

    area_conds = []
    if filters.get("area_10"):
        area_conds.append(df["전용면적"] <= 40)
    if filters.get("area_20"):
        area_conds.append((df["전용면적"] > 40) & (df["전용면적"] <= 60))
    if filters.get("area_30_early"):
        area_conds.append((df["전용면적"] > 60) & (df["전용면적"] <= 75))
    if filters.get("area_30_mid"):
        area_conds.append((df["전용면적"] > 75) & (df["전용면적"] <= 85))
    if filters.get("area_40"):
        area_conds.append((df["전용면적"] > 85) & (df["전용면적"] <= 115))
    if filters.get("area_50"):
        area_conds.append(df["전용면적"] > 115)
    if area_conds:
        combined_area = area_conds[0]
        for c in area_conds[1:]:
            combined_area = combined_area | c
        mask &= combined_area

    if any(filters.get(k) for k in FLOOR_KEYS) and not all(filters.get(k) for k in FLOOR_KEYS):
        floor_conds = []
        if filters.get("floor_low"):
            floor_conds.append((df["층"] >= 1) & (df["층"] <= 5))
        if filters.get("floor_mid"):
            floor_conds.append((df["층"] >= 6) & (df["층"] <= 15))
        if filters.get("floor_high"):
            floor_conds.append(df["층"] >= 16)
        if floor_conds:
            combined_floor = floor_conds[0]
            for c in floor_conds[1:]:
                combined_floor = combined_floor | c
            mask &= combined_floor

    if any(filters.get(k) for k in AGE_KEYS) and not all(filters.get(k) for k in AGE_KEYS):
        age_conds = []
        if filters.get("age_new"):
            age_conds.append(df["건축년도"] >= 2022)
        if filters.get("age_old"):
            age_conds.append(df["건축년도"] <= 2021)
        if age_conds:
            combined_age = age_conds[0]
            for c in age_conds[1:]:
                combined_age = combined_age | c
            mask &= combined_age

    if selected_gugun:
        mask &= df["구군"] == selected_gugun

    if selected_price_bin is not None:
        b_low, b_high = selected_price_bin
        mask &= (df["거래금액"] >= b_low) & (df["거래금액"] < b_high)

    return df[mask].copy()


def render_sidebar_price_histogram(df_for_hist: pd.DataFrame, is_dark: bool) -> None:
    st.markdown('<div class="section-label">5,000만 원 단위 가격 빈도수 분포</div>', unsafe_allow_html=True)
    if df_for_hist.empty:
        st.caption("현재 조건에 해당하는 가격 분포 데이터가 없습니다.")
        return

    bin_starts = (df_for_hist["거래금액"] // 5000) * 5000
    counts = bin_starts.value_counts().sort_index()

    labels: List[str] = []
    intervals: List[Tuple[int, int]] = []
    values: List[int] = []
    colors: List[str] = []

    current_bin = st.session_state.selected_price_bin
    sel_color = "#00E5FF" if is_dark else "#2563EB"
    base_color = "#2563EB" if is_dark else "#93C5FD"
    for b_start, cnt in counts.items():
        b_s = int(b_start)
        b_e = b_s + 5000
        lbl = f"{b_s:,}~{b_e:,}만"
        labels.append(lbl)
        intervals.append((b_s, b_e))
        values.append(int(cnt))
        colors.append(sel_color if current_bin == (b_s, b_e) else base_color)

    fig = go.Figure(
        data=[
            go.Bar(
                x=labels,
                y=values,
                marker=dict(
                    color=colors,
                    line=dict(color="rgba(125, 211, 252, 0.55)" if is_dark else "rgba(37, 99, 235, 0.25)", width=1),
                ),
                hovertemplate="가격 구간: %{x}<br>거래 건수: %{y:,}건<extra></extra>",
            )
        ]
    )
    fig.update_layout(
        height=230,
        margin=dict(l=8, r=8, t=10, b=45),
        paper_bgcolor="#071124" if is_dark else "rgba(0,0,0,0)",
        plot_bgcolor="#071124" if is_dark else "rgba(0,0,0,0)",
        font=dict(color="#E2E8F0" if is_dark else "#334155"),
        xaxis=dict(
            showgrid=False,
            tickangle=-35,
            tickfont=dict(size=10, color="#93C5FD" if is_dark else "#334155"),
            zeroline=False,
        ),
        yaxis=dict(
            showgrid=False,
            showticklabels=False,
            zeroline=False,
        ),
        bargap=0.22,
    )

    if current_bin is not None:
        st.caption(f"선택 구간 필터 적용 중: {current_bin[0]:,}만 ~ {current_bin[1]:,}만 원 (막대 재클릭 시 해제)")
    else:
        st.caption("막대를 클릭하면 해당 5,000만 원 구간으로 추가 필터링됩니다.")

    event = st.plotly_chart(
        fig,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key=f"sidebar_price_hist_{st.session_state.hist_key_id}_{st.session_state.theme_mode}",
        config={"displayModeBar": False},
    )

    pts = event.selection.points if (event and hasattr(event, "selection") and event.selection) else []
    if pts:
        pt = pts[0]
        clicked_interval: Optional[Tuple[int, int]] = None
        if "point_index" in pt and 0 <= pt["point_index"] < len(intervals):
            clicked_interval = intervals[pt["point_index"]]
        elif "x" in pt and pt["x"] in labels:
            clicked_interval = intervals[labels.index(pt["x"])]

        if clicked_interval is not None:
            if st.session_state.selected_price_bin == clicked_interval:
                st.session_state.selected_price_bin = None
            else:
                st.session_state.selected_price_bin = clicked_interval
            st.session_state.detail_mode = False
            st.session_state.selected_apt_record = None
            st.session_state.prev_selected_rows = []
            st.session_state.hist_key_id += 1
            st.session_state.map_key_id += 1
            st.session_state.table_key_id += 1
            st.rerun()


def render_sidebar(is_dark: bool) -> Tuple[Optional[object], str, str, bool]:
    vworld_wmts_ok = False
    with st.sidebar:
        up_hdr_col, up_btn_col = st.columns([1.35, 1.0])
        with up_hdr_col:
            st.markdown(
                '<div class="section-label" style="margin: 0.35rem 0 0.25rem 0;">실거래가 파일 업로드</div>',
                unsafe_allow_html=True,
            )
        with up_btn_col:
            st.button(
                "예시 데이터",
                key="btn_sample_data",
                type="primary" if st.session_state.use_sample_data else "secondary",
                use_container_width=True,
                help="파일을 업로드하지 않고 예시 데이터(Project Data.xlsx)를 불러와 시연합니다.",
                on_click=cb_load_sample_data,
            )
        uploaded_file = st.file_uploader(
            "부산광역시 아파트 매매 실거래가 (.xlsx)",
            type=["xlsx"],
            key=f"xlsx_uploader_{st.session_state.uploader_key_id}",
            help="국토교통부 실거래가 공개시스템에서 내려받은 부산광역시 아파트 매매 XLSX 파일을 업로드하세요.",
        )
        if st.session_state.use_sample_data and uploaded_file is None:
            st.caption("현재 예시 데이터(Project Data.xlsx)가 적용되어 있습니다.")

        st.markdown('<div class="section-label">API 병행 연동 설정 (카카오 + 브이월드)</div>', unsafe_allow_html=True)
        kakao_key_input = st.text_input(
            "1) 카카오 REST API 키",
            value=st.session_state.kakao_api_key,
            type="password",
            placeholder="Kakao Developers REST API 키 입력",
            help="정밀 주소·단지 좌표 매핑 및 상권·역·학교·병원·편의점 탐색",
        ).strip()

        vworld_key_input = st.text_input(
            "2) 브이월드(V-World) 인증키",
            value=st.session_state.vworld_api_key,
            type="password",
            placeholder="국토교통부 브이월드 인증키 입력",
            help="도로명 보조 좌표 매핑 + 공공 인프라 동시 병합 + 한글 배경 지도 타일",
        ).strip()

        k_ok, k_msg = verify_kakao_api_key(kakao_key_input) if kakao_key_input else (False, "")
        v_geo_ok, vworld_wmts_ok, v_msg = (
            verify_vworld_api_key(vworld_key_input) if vworld_key_input else (False, False, "")
        )

        if k_ok and (v_geo_ok or vworld_wmts_ok):
            st.markdown(
                '<div class="api-status-badge hybrid-ok">카카오 + 브이월드 하이브리드 병행 모드 활성화됨 (이중 지오코딩 · 인프라 동시 병합 · 한글 지도)</div>',
                unsafe_allow_html=True,
            )
        else:
            if kakao_key_input:
                badge_cls = "kakao-ok" if k_ok else "error"
                st.markdown(
                    f'<div class="api-status-badge {badge_cls}">{html.escape(k_msg)}</div>',
                    unsafe_allow_html=True,
                )
            if vworld_key_input:
                v_cls = "active" if (v_geo_ok or vworld_wmts_ok) else "error"
                st.markdown(
                    f'<div class="api-status-badge {v_cls}">{html.escape(v_msg)}</div>',
                    unsafe_allow_html=True,
                )
            if not kakao_key_input and not vworld_key_input:
                st.markdown(
                    '<div class="api-status-badge">API 키 미입력 상태 (두 키를 함께 입력하면 정밀 좌표·인프라 병합·한글 지도가 동시 활성화됩니다)</div>',
                    unsafe_allow_html=True,
                )

        if st.session_state.processed_df is not None:
            st.markdown('<div class="section-label">업로드 데이터 확인 (상위 5행, 직거래 제외)</div>', unsafe_allow_html=True)
            preview_cols = ["구군", "단지명", "전용면적", "거래금액", "층", "건축년도"]
            preview_df = st.session_state.processed_df[preview_cols].head(5)
            preview_view = (
                preview_df.style.set_properties(**{"background-color": "#09142B", "color": "#E2E8F0"})
                if is_dark
                else preview_df
            )
            st.dataframe(
                preview_view,
                use_container_width=True,
                hide_index=True,
            )

        st.markdown('<div class="section-label">사용자 유형 선택 (픽토그램 직접 클릭)</div>', unsafe_allow_html=True)
        u_keys = list(USER_TYPES.keys())
        for row_start in range(0, len(u_keys), 2):
            cols = st.columns(2)
            for idx_in_row in range(2):
                u_name = u_keys[row_start + idx_in_row]
                u_info = USER_TYPES[u_name]
                is_sel = st.session_state.selected_user_type == u_name
                with cols[idx_in_row]:
                    st.button(
                        u_name,
                        key=u_info["id"],
                        type="primary" if is_sel else "secondary",
                        use_container_width=True,
                        on_click=cb_select_user_type,
                        args=(u_name,),
                    )

        if st.session_state.selected_user_type:
            sel_type = st.session_state.selected_user_type
            sel_spec = USER_TYPES[sel_type]
            title_c = "#38BDF8" if is_dark else "#1D4ED8"
            rec_html = (
                '<div class="rec-box">'
                f'<div style="font-weight:800; color:{title_c}; margin-bottom:3px;">[{html.escape(sel_type)}] 맞춤 추천 기준</div>'
                f'<div><strong>추천 조건:</strong> {html.escape(sel_spec["summary"])}</div>'
                f'<div><strong>추천 이유:</strong> {html.escape(sel_spec["reason"])}</div>'
                '</div>'
            )
            st.markdown(rec_html, unsafe_allow_html=True)
            st.button(
                "추천 조건 적용",
                key="btn_apply_rec",
                use_container_width=True,
                on_click=cb_apply_recommendation,
            )

        st.markdown('<div class="section-label">가용 예산 설정 (미입력·0원 시 전체 허용)</div>', unsafe_allow_html=True)
        b_kor_col1, b_kor_col2 = st.columns(2)
        with b_kor_col1:
            st.text_input(
                "최소 예산 (한글)",
                key="min_budget_kor",
                placeholder="예: 일억 오천만",
                on_change=cb_sync_min_from_kor,
            )
        with b_kor_col2:
            st.text_input(
                "최대 예산 (한글)",
                key="max_budget_kor",
                placeholder="예: 오억",
                on_change=cb_sync_max_from_kor,
            )

        b_num_col1, b_num_col2 = st.columns(2)
        with b_num_col1:
            st.number_input(
                "최소 금액(만원) ~부터",
                min_value=0,
                max_value=2_000_000,
                step=1000,
                key="min_budget_num",
                on_change=cb_sync_min_from_num,
            )
        with b_num_col2:
            st.number_input(
                "최대 금액(만원) ~까지",
                min_value=0,
                max_value=2_000_000,
                step=1000,
                key="max_budget_num",
                on_change=cb_sync_max_from_num,
            )
        if st.session_state.min_budget_num > 0 or st.session_state.max_budget_num > 0:
            min_txt = f"{st.session_state.min_budget_num:,}만 원" if st.session_state.min_budget_num > 0 else "제한 없음"
            max_txt = f"{st.session_state.max_budget_num:,}만 원" if st.session_state.max_budget_num > 0 else "제한 없음"
            st.caption(f"연동 금액: {min_txt} ~ {max_txt}")

        st.markdown('<div class="section-label">희망 주거 면적 (전용면적 기준)</div>', unsafe_allow_html=True)
        st.caption("괄호 안 평형은 전용면적 대비 공급면적 추정치이며, 미체크 시 전체 면적을 허용합니다.")
        st.checkbox("10평대: 40㎡ 이하 (10~17평형)", key="area_10")
        st.checkbox("20평대: 40㎡ 초과 ~ 60㎡ 이하 (20~25평형, 주력 59㎡)", key="area_20")
        st.checkbox("30평대 초반: 60㎡ 초과 ~ 75㎡ 이하 (28~30평형, 주력 74㎡)", key="area_30_early")
        st.checkbox("30평대 중반: 75㎡ 초과 ~ 85㎡ 이하 (32~34평형, 주력 84㎡)", key="area_30_mid")
        st.checkbox("40평대: 85㎡ 초과 ~ 115㎡ 이하 (38~45평형, 주력 101·114㎡)", key="area_40")
        st.checkbox("50평대 이상: 115㎡ 초과 (46평형 이상)", key="area_50")

        st.markdown('<div class="section-label">희망 층수</div>', unsafe_allow_html=True)
        f_col1, f_col2, f_col3 = st.columns(3)
        with f_col1:
            st.checkbox("저층(1~5층)", key="floor_low")
        with f_col2:
            st.checkbox("중층(6~15층)", key="floor_mid")
        with f_col3:
            st.checkbox("고층(16층+)", key="floor_high")

        st.markdown('<div class="section-label">건축경과연수</div>', unsafe_allow_html=True)
        st.checkbox("신축 (2022년 이후 건축)", key="age_new")
        st.checkbox("구축 (2021년 포함 이전 건축)", key="age_old")

        st.markdown("<div style='margin-top:12px;'></div>", unsafe_allow_html=True)
        act_col1, act_col2 = st.columns(2)
        with act_col1:
            st.button(
                "검색 조건 초기화",
                use_container_width=True,
                on_click=cb_reset_filters,
            )
        with act_col2:
            st.button(
                "검색 실행",
                type="primary",
                use_container_width=True,
                on_click=cb_execute_search,
            )

        if st.session_state.processed_df is not None:
            hist_base_df = filter_dataframe(
                st.session_state.processed_df,
                st.session_state.applied_filters,
                selected_gugun=st.session_state.selected_gugun,
                selected_price_bin=None,
            )
            render_sidebar_price_histogram(hist_base_df, is_dark)

    return uploaded_file, kakao_key_input, vworld_key_input, vworld_wmts_ok


def render_gugun_grid(df_before_gugun: pd.DataFrame) -> None:
    if df_before_gugun.empty:
        return
    gugun_counts = df_before_gugun["구군"].value_counts().sort_index()
    active_guguns = [(g, int(cnt)) for g, cnt in gugun_counts.items() if cnt > 0]
    if not active_guguns:
        return

    st.markdown('<div class="section-label">구·군별 거래내역 필터 (클릭 시 지역 필터링 / 재클릭 시 전체 복귀)</div>', unsafe_allow_html=True)
    cols_per_row = 4
    for i in range(0, len(active_guguns), cols_per_row):
        row_items = active_guguns[i : i + cols_per_row]
        cols = st.columns(cols_per_row)
        for j, (g_name, cnt) in enumerate(row_items):
            is_selected = st.session_state.selected_gugun == g_name
            btn_label = f"{g_name}  |  거래내역 {cnt:,}건"
            with cols[j]:
                if st.button(
                    btn_label,
                    key=f"btn_gugun_{g_name}",
                    type="primary" if is_selected else "secondary",
                    use_container_width=True,
                ):
                    if is_selected:
                        st.session_state.selected_gugun = None
                    else:
                        st.session_state.selected_gugun = g_name
                    st.session_state.detail_mode = False
                    st.session_state.selected_apt_record = None
                    st.session_state.prev_selected_rows = []
                    st.session_state.map_key_id += 1
                    st.session_state.table_key_id += 1
                    st.session_state.hist_key_id += 1
                    st.rerun()


def _estimate_mapbox_zoom(lat_span: float, lon_span: float) -> float:
    span = max(lat_span * 1.25, lon_span)
    if span <= 0.004:
        return 15.0
    if span <= 0.012:
        return 13.8
    if span <= 0.03:
        return 12.8
    if span <= 0.07:
        return 11.7
    if span <= 0.14:
        return 10.9
    if span <= 0.26:
        return 10.1
    return 9.5


def _get_map_trace_and_layout() -> Tuple[object, str, str]:
    if hasattr(go, "Scattermapbox"):
        return go.Scattermapbox, "mapbox", "zoom"
    return go.Scattermap, "map", "pan"


def _resolve_map_base_and_layers(
    style_code: str,
    vworld_api_key: str,
) -> Tuple[str, List[Dict], bool, bool]:
    clean_v = (vworld_api_key or "").strip()
    if style_code == "carto-darkmatter":
        return "carto-darkmatter", [], True, True
    if clean_v and style_code == "vworld-base":
        return (
            "carto-positron",
            [
                {
                    "below": "traces",
                    "sourcetype": "raster",
                    "source": [f"https://api.vworld.kr/req/wmts/1.0.0/{clean_v}/Base/{{z}}/{{y}}/{{x}}.png"],
                }
            ],
            True,
            False,
        )
    if clean_v and style_code == "vworld-white":
        return (
            "carto-positron",
            [
                {
                    "below": "traces",
                    "sourcetype": "raster",
                    "source": [f"https://api.vworld.kr/req/wmts/1.0.0/{clean_v}/white/{{z}}/{{y}}/{{x}}.png"],
                }
            ],
            True,
            False,
        )
    if clean_v and style_code == "vworld-satellite":
        return (
            "carto-darkmatter",
            [
                {
                    "below": "traces",
                    "sourcetype": "raster",
                    "source": [f"https://api.vworld.kr/req/wmts/1.0.0/{clean_v}/Satellite/{{z}}/{{y}}/{{x}}.jpeg"],
                },
                {
                    "below": "traces",
                    "sourcetype": "raster",
                    "source": [f"https://api.vworld.kr/req/wmts/1.0.0/{clean_v}/Hybrid/{{z}}/{{y}}/{{x}}.png"],
                },
            ],
            True,
            True,
        )
    if style_code == "open-street-map":
        return "open-street-map", [], False, False
    if style_code == "carto-voyager":
        return "carto-voyager", [], True, False
    return "carto-positron", [], True, False


def build_overview_plotly_map(
    filtered_df: pd.DataFrame,
    vworld_api_key: str,
    style_code: str,
    is_dark: bool,
) -> Tuple[go.Figure, pd.DataFrame]:
    complex_df = (
        filtered_df.sort_values("계약날짜", ascending=False)
        .groupby(["구군", "단지명", "소재지"], as_index=False)
        .agg(
            위도=("위도", "first"),
            경도=("경도", "first"),
            평형표시=("평형표시", "first"),
            전용면적=("전용면적", "first"),
            거래금액=("거래금액", "first"),
            평당가격=("평당가격", "first"),
            층=("층", "first"),
            건축년도=("건축년도", "first"),
            계약날짜=("계약날짜", "first"),
            거래건수=("거래금액", "count"),
        )
        .dropna(subset=["위도", "경도"])
        .reset_index(drop=True)
    )

    min_lat, max_lat = float(complex_df["위도"].min()), float(complex_df["위도"].max())
    min_lon, max_lon = float(complex_df["경도"].min()), float(complex_df["경도"].max())
    center_lat = (min_lat + max_lat) / 2.0
    center_lon = (min_lon + max_lon) / 2.0
    zoom_val = _estimate_mapbox_zoom(max_lat - min_lat, max_lon - min_lon)

    TraceCls, layout_key, default_dragmode = _get_map_trace_and_layout()
    base_style, raster_layers, _, is_dark_bg = _resolve_map_base_and_layers(style_code, vworld_api_key)

    custom_rows = [
        [str(r.단지명), int(r.거래건수), int(idx), f"{int(r.거래금액):,}만원"]
        for idx, r in enumerate(complex_df.itertuples(index=False))
    ]

    fig = go.Figure()
    if is_dark_bg:
        fig.add_trace(
            TraceCls(
                lat=[float(v) for v in complex_df["위도"]],
                lon=[float(v) for v in complex_df["경도"]],
                mode="markers",
                marker=dict(size=20, color="rgba(0, 229, 255, 0.25)", opacity=1.0),
                hoverinfo="skip",
                showlegend=False,
            )
        )

    fig.add_trace(
        TraceCls(
            lat=[float(v) for v in complex_df["위도"]],
            lon=[float(v) for v in complex_df["경도"]],
            mode="markers",
            marker=dict(
                size=12 if is_dark_bg else 13,
                color="#00E5FF" if is_dark_bg else "#2563EB",
                opacity=0.94,
            ),
            customdata=custom_rows,
            hovertemplate=(
                "<b>%{customdata[0]}</b> (거래 %{customdata[1]}건)<br>"
                "최근 실거래가: %{customdata[3]}<br>"
                "마커를 클릭하면 주변 650m 인프라 지도로 확대됩니다.<extra></extra>"
            ),
            showlegend=False,
        )
    )

    map_cfg: Dict = dict(
        style=base_style,
        center=dict(lat=center_lat, lon=center_lon),
        zoom=zoom_val,
    )
    if raster_layers:
        map_cfg["layers"] = raster_layers

    fig.update_layout(
        **{layout_key: map_cfg},
        height=460,
        margin=dict(l=0, r=0, t=0, b=0),
        dragmode=default_dragmode,
        clickmode="event+select",
        paper_bgcolor="#071124" if is_dark else "#FFFFFF",
    )
    return fig, complex_df


def _create_circle_polygon(lat: float, lon: float, radius_m: float = 650.0, num_pts: int = 60) -> Tuple[List[float], List[float]]:
    lats: List[float] = []
    lons: List[float] = []
    lat_rad = math.radians(lat)
    for i in range(num_pts + 1):
        ang = 2.0 * math.pi * i / num_pts
        d_lat = (radius_m / 111320.0) * math.cos(ang)
        d_lon = (radius_m / (111320.0 * max(math.cos(lat_rad), 0.1))) * math.sin(ang)
        lats.append(round(lat + d_lat, 6))
        lons.append(round(lon + d_lon, 6))
    return lats, lons


def build_detail_plotly_map(
    record: Dict,
    poi_df: pd.DataFrame,
    vworld_api_key: str,
    style_code: str,
    show_all_labels: bool,
    is_dark: bool,
) -> go.Figure:
    lat = float(record["위도"])
    lon = float(record["경도"])
    c_lats, c_lons = _create_circle_polygon(lat, lon, radius_m=650.0)

    TraceCls, layout_key, default_dragmode = _get_map_trace_and_layout()
    base_style, raster_layers, style_supports_text, is_dark_bg = _resolve_map_base_and_layers(
        style_code, vworld_api_key
    )
    infra_cats = _get_infra_categories(is_dark_bg)

    fig = go.Figure()

    # 1) 반경 650m 생활권 원형 영역
    fig.add_trace(
        TraceCls(
            lat=c_lats,
            lon=c_lons,
            mode="lines",
            fill="toself",
            fillcolor="rgba(0, 229, 255, 0.12)" if is_dark_bg else "rgba(37, 99, 235, 0.09)",
            line=dict(color="#00E5FF" if is_dark_bg else "#2563EB", width=2.5),
            name="반경 650m 생활권",
            hoverinfo="skip",
        )
    )

    # 2) 주변 6대 인프라 마커
    for cat_name, spec in infra_cats.items():
        cat_rows = poi_df[poi_df["category"] == cat_name] if not poi_df.empty else pd.DataFrame()
        if cat_rows.empty:
            continue

        use_text = style_supports_text and (show_all_labels or spec["show_label"])
        display_mode = "markers+text" if use_text else "markers"

        cat_lats = [float(v) for v in cat_rows["lat"]]
        cat_lons = [float(v) for v in cat_rows["lon"]]
        cat_custom = [
            [
                str(r.category),
                str(r.name),
                int(r.dist_m),
                str(r.address) if r.address else "주소 정보 없음",
                str(r.source),
            ]
            for r in cat_rows.itertuples(index=False)
        ]

        fig.add_trace(
            TraceCls(
                lat=cat_lats,
                lon=cat_lons,
                mode="markers",
                marker=dict(
                    size=spec["size"] + 4,
                    color="#040814" if is_dark_bg else "#FFFFFF",
                    opacity=0.95,
                ),
                hoverinfo="skip",
                showlegend=False,
            )
        )

        trace_kwargs: Dict = dict(
            lat=cat_lats,
            lon=cat_lons,
            mode=display_mode,
            name=f"{cat_name} ({len(cat_rows)})",
            marker=dict(
                size=spec["size"],
                color=spec["color"],
                opacity=0.96,
            ),
            customdata=cat_custom,
            hovertemplate=(
                "<b>[%{customdata[0]}] %{customdata[1]}</b><br>"
                "주소: %{customdata[3]}<br>"
                "단지로부터 직선거리: 약 %{customdata[2]:,}m<br>"
                "출처: %{customdata[4]}<extra></extra>"
            ),
        )
        if use_text:
            trace_kwargs["text"] = [str(v) for v in cat_rows["name"]]
            trace_kwargs["textposition"] = "top center"
            trace_kwargs["textfont"] = dict(
                size=11,
                color=spec["color"] if is_dark_bg else "#0F172A",
            )

        fig.add_trace(TraceCls(**trace_kwargs))

    # 3) 선택 아파트 단지 중심 발광(Glow) 마커
    fig.add_trace(
        TraceCls(
            lat=[lat],
            lon=[lon],
            mode="markers",
            marker=dict(
                size=42 if is_dark_bg else 38,
                color="rgba(0, 229, 255, 0.28)" if is_dark_bg else "rgba(56, 189, 248, 0.35)",
                opacity=1.0,
            ),
            hoverinfo="skip",
            showlegend=False,
        )
    )
    fig.add_trace(
        TraceCls(
            lat=[lat],
            lon=[lon],
            mode="markers",
            marker=dict(size=27, color="#FFFFFF", opacity=0.98),
            hoverinfo="skip",
            showlegend=False,
        )
    )

    center_kwargs: Dict = dict(
        lat=[lat],
        lon=[lon],
        mode="markers+text" if style_supports_text else "markers",
        name="선택 아파트 단지",
        marker=dict(size=18, color="#00E5FF" if is_dark_bg else "#2563EB", opacity=1.0),
        hovertemplate=(
            f"<b>[선택 단지] {html.escape(str(record['단지명']))}</b><br>"
            f"소재지: {html.escape(str(record['소재지']))}<br>"
            f"거래금액: {int(record['거래금액']):,}만원<br>"
            f"1평당 가격: {int(record['평당가격']):,}만원<extra></extra>"
        ),
    )
    if style_supports_text:
        center_kwargs["text"] = [str(record["단지명"])]
        center_kwargs["textposition"] = "bottom center"
        center_kwargs["textfont"] = dict(
            size=13,
            color="#67E8F9" if is_dark_bg else "#1D4ED8",
        )

    fig.add_trace(TraceCls(**center_kwargs))

    map_cfg: Dict = dict(
        style=base_style,
        center=dict(lat=lat, lon=lon),
        zoom=15.3,
    )
    if raster_layers:
        map_cfg["layers"] = raster_layers

    fig.update_layout(
        **{layout_key: map_cfg},
        height=470,
        margin=dict(l=0, r=0, t=38, b=0),
        dragmode=default_dragmode,
        paper_bgcolor="#071124" if is_dark else "#FFFFFF",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.01,
            xanchor="left",
            x=0,
            bgcolor="rgba(7, 17, 36, 0.92)" if is_dark else "rgba(255, 255, 255, 0.95)",
            font=dict(size=11, color="#E2E8F0" if is_dark else "#0F172A"),
        ),
    )
    return fig


def render_detail_info_cards(record: Dict) -> None:
    items = [
        ("아파트 단지명", str(record["단지명"])),
        ("소재지", str(record["소재지"])),
        ("평형 및 전용면적", str(record["평형표시"])),
        ("거래금액", f"{int(record['거래금액']):,}만원"),
        ("전용면적 기준 1평당 가격", f"{int(record['평당가격']):,}만원"),
        ("층수", f"{int(record['층'])}층"),
        ("건축연도", f"{int(record['건축년도'])}년"),
        ("계약날짜", str(record["계약날짜"])),
    ]
    cards_html = "".join(
        f'<div class="detail-metric-card">'
        f'<div class="detail-metric-label">{html.escape(lbl)}</div>'
        f'<div class="detail-metric-value">{html.escape(val)}</div>'
        f'</div>'
        for lbl, val in items
    )
    st.markdown(f'<div class="detail-grid-2x4">{cards_html}</div>', unsafe_allow_html=True)


def render_infra_summary_badges(poi_df: pd.DataFrame, is_dark: bool) -> None:
    infra_cats = _get_infra_categories(is_dark)
    badges: List[str] = []
    for cat_name, spec in infra_cats.items():
        cnt = int((poi_df["category"] == cat_name).sum()) if not poi_df.empty else 0
        badges.append(
            f'<span class="infra-badge">'
            f'<span class="infra-dot" style="background-color:{spec["color"]}; color:{spec["color"]};"></span>'
            f'{html.escape(cat_name)} {cnt}곳'
            f'</span>'
        )
    st.markdown(f'<div class="infra-badge-bar">{"".join(badges)}</div>', unsafe_allow_html=True)


def render_pyeong_price_line_chart(filtered_df: pd.DataFrame, is_dark: bool) -> None:
    st.markdown('<div class="section-label">전용면적 기준 1평당 가격 추이 및 단지별 비교</div>', unsafe_allow_html=True)
    cap_col, mode_col = st.columns([2.2, 1])
    with mode_col:
        view_mode = st.radio(
            "비교 기준",
            options=["계약일자별 추이 (단지별 구분)", "단지별 평균 비교"],
            horizontal=True,
            label_visibility="collapsed",
        )

    line_colors = _get_line_colors(is_dark)
    bg_col = "#071124" if is_dark else "#FFFFFF"
    font_col = "#E2E8F0" if is_dark else "#0F172A"
    tick_col = "#93C5FD" if is_dark else "#334155"
    grid_col = "rgba(56, 189, 248, 0.14)" if is_dark else "#EFF6FF"
    fill_col = "rgba(0, 229, 255, 0.14)" if is_dark else "rgba(37, 99, 235, 0.14)"

    if view_mode == "계약일자별 추이 (단지별 구분)":
        work_df = filtered_df.copy()
        work_df["계약일자_dt"] = pd.to_datetime(work_df["계약날짜"], errors="coerce")
        work_df = work_df.dropna(subset=["계약일자_dt"]).sort_values("계약일자_dt")

        total_complexes = work_df["단지명"].nunique()
        max_lines = 15
        top_complex_names = (
            work_df["단지명"]
            .value_counts()
            .head(max_lines)
            .index.tolist()
        )
        with cap_col:
            if total_complexes > max_lines:
                st.caption(
                    f"시인성을 위해 거래 건수 상위 {max_lines}개 단지를 단지별 색상 선으로 표시합니다. (범례 클릭으로 개별 단지 표시/숨김 가능)"
                )
            else:
                st.caption("가로축은 계약날짜, 세로축은 1평당 가격이며 아파트 단지별로 서로 다른 선 색상으로 구분됩니다.")

        sub_df = work_df[work_df["단지명"].isin(top_complex_names)].copy()
        daily_apt_df = (
            sub_df.groupby(["단지명", "계약일자_dt", "계약날짜"], as_index=False)
            .agg(
                평당가격=("평당가격", "mean"),
                공급평형=("공급평형", "median"),
                전용면적=("전용면적", "mean"),
                거래건수=("평당가격", "count"),
            )
            .sort_values("계약일자_dt")
        )
        daily_apt_df["평당가격"] = daily_apt_df["평당가격"].round().astype(int)
        daily_apt_df["공급평형"] = daily_apt_df["공급평형"].round().astype(int)

        fig = go.Figure()
        single_complex = len(top_complex_names) == 1
        for idx, apt_name in enumerate(top_complex_names):
            apt_rows = daily_apt_df[daily_apt_df["단지명"] == apt_name]
            color_hex = line_colors[idx % len(line_colors)]
            fig.add_trace(
                go.Scatter(
                    x=apt_rows["계약일자_dt"],
                    y=apt_rows["평당가격"],
                    name=apt_name,
                    mode="lines+markers",
                    line=dict(color=color_hex, width=2.4),
                    marker=dict(size=6, color=color_hex),
                    fill="tozeroy" if single_complex else None,
                    fillcolor=fill_col if single_complex else None,
                    customdata=apt_rows[["단지명", "공급평형", "전용면적", "계약날짜", "거래건수"]].values,
                    hovertemplate=(
                        "<b>%{customdata[0]}</b><br>"
                        "계약날짜: %{customdata[3]}<br>"
                        "평형: %{customdata[1]}평형 (전용 %{customdata[2]:.2f}㎡)<br>"
                        "1평당 가격: %{y:,.0f}만원 (당일 %{customdata[4]}건)<extra></extra>"
                    ),
                )
            )

        fig.update_layout(
            height=330,
            margin=dict(l=16, r=16, t=14, b=40),
            paper_bgcolor=bg_col,
            plot_bgcolor=bg_col,
            font=dict(color=font_col),
            hovermode="closest",
            xaxis=dict(
                title="계약날짜",
                type="date",
                tickformat="%Y-%m-%d",
                showgrid=False,
                tickfont=dict(color=tick_col),
            ),
            yaxis=dict(
                title="1평당 가격 (만원)",
                gridcolor=grid_col,
                tickformat=",",
                tickfont=dict(color=tick_col),
                zeroline=False,
            ),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="left",
                x=0,
                font=dict(size=11, color=font_col),
            ),
        )
    else:
        with cap_col:
            st.caption("현재 조건 내 주요 아파트 단지별 평균 1평당 가격 비교입니다.")
        comp_df = (
            filtered_df.groupby("단지명", as_index=False)
            .agg(
                평당가격=("평당가격", "mean"),
                공급평형=("공급평형", "median"),
                전용면적=("전용면적", "mean"),
                계약날짜=("계약날짜", "max"),
            )
            .sort_values("평당가격", ascending=False)
            .head(50)
        )
        comp_df["평당가격"] = comp_df["평당가격"].round().astype(int)
        comp_df["공급평형"] = comp_df["공급평형"].round().astype(int)
        fig = go.Figure(
            data=[
                go.Scatter(
                    x=comp_df["단지명"],
                    y=comp_df["평당가격"],
                    mode="lines+markers",
                    line=dict(color="#00E5FF" if is_dark else "#2563EB", width=2.5),
                    marker=dict(size=6, color="#38BDF8" if is_dark else "#0EA5E9"),
                    fill="tozeroy",
                    fillcolor=fill_col,
                    customdata=comp_df[["단지명", "공급평형", "전용면적", "계약날짜"]].values,
                    hovertemplate=(
                        "<b>%{customdata[0]}</b><br>"
                        "대표 평형: %{customdata[1]}평형 (평균 전용 %{customdata[2]:.2f}㎡)<br>"
                        "평균 1평당 가격: %{y:,.0f}만원<br>"
                        "최근 계약일: %{customdata[3]}<extra></extra>"
                    ),
                )
            ]
        )
        fig.update_layout(
            height=310,
            margin=dict(l=16, r=16, t=14, b=50),
            paper_bgcolor=bg_col,
            plot_bgcolor=bg_col,
            font=dict(color=font_col),
            xaxis=dict(tickangle=-35, showgrid=False, tickfont=dict(color=tick_col)),
            yaxis=dict(
                title="1평당 가격 (만원)",
                gridcolor=grid_col,
                tickformat=",",
                tickfont=dict(color=tick_col),
                zeroline=False,
            ),
        )

    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


def render_transaction_table(filtered_df: pd.DataFrame, is_dark: bool) -> None:
    st.markdown('<div class="section-label">실거래 내역 상세 목록 (행 좌측 체크박스 선택 시 주변 인프라 확대 지도 연동)</div>', unsafe_allow_html=True)

    sort_col1, sort_col2, sort_col3 = st.columns([1.2, 1.2, 2.6])
    with sort_col1:
        sort_by = st.selectbox("정렬 기준", options=["계약날짜", "거래금액", "평당가격"], index=0)
    with sort_col2:
        sort_order = st.selectbox("정렬 순서", options=["내림차순", "오름차순"], index=0)
    with sort_col3:
        st.caption(f"현재 표시 거래내역: 총 {len(filtered_df):,}건 | 단지 수: {filtered_df['단지명'].nunique():,}개")

    ascending = sort_order == "오름차순"
    sorted_df = filtered_df.sort_values(by=sort_by, ascending=ascending).reset_index(drop=True)

    display_cols = [
        "구군",
        "단지명",
        "소재지",
        "평형표시",
        "거래금액",
        "평당가격",
        "층",
        "건축년도",
        "계약날짜",
    ]
    table_df = sorted_df[display_cols].copy()

    styled_table = (
        table_df.style.format(
            {
                "거래금액": "{:,.0f}만원",
                "평당가격": "{:,.0f}만원",
            }
        ).set_properties(
            subset=["건축년도", "층"],
            **{"text-align": "center"},
        )
    )
    if is_dark:
        styled_table = styled_table.set_properties(
            **{"background-color": "#09142B", "color": "#E2E8F0"}
        )

    table_event = st.dataframe(
        styled_table,
        use_container_width=True,
        hide_index=True,
        height=390,
        on_select="rerun",
        selection_mode="single-row",
        key=f"tx_dataframe_{st.session_state.table_key_id}",
        column_config={
            "구군": st.column_config.TextColumn("구·군", width="small"),
            "단지명": st.column_config.TextColumn("아파트 단지명", width="medium"),
            "소재지": st.column_config.TextColumn("소재지", width="large"),
            "평형표시": st.column_config.TextColumn("평형 및 전용면적", width="medium"),
            "거래금액": st.column_config.NumberColumn("거래금액"),
            "평당가격": st.column_config.NumberColumn("1평당 가격"),
            "층": st.column_config.NumberColumn("층수", format="%d층"),
            "건축년도": st.column_config.NumberColumn("건축년도", format="%d년"),
            "계약날짜": st.column_config.TextColumn("계약날짜", width="small"),
        },
    )

    selected_rows = (
        list(table_event.selection.rows)
        if (table_event and hasattr(table_event, "selection") and table_event.selection)
        else []
    )
    prev_rows = st.session_state.prev_selected_rows

    if selected_rows != prev_rows:
        st.session_state.prev_selected_rows = selected_rows
        if selected_rows:
            sel_idx = selected_rows[0]
            if 0 <= sel_idx < len(sorted_df):
                st.session_state.selected_apt_record = sorted_df.iloc[sel_idx].to_dict()
                st.session_state.detail_mode = True
                st.session_state.detail_map_key_id += 1
                st.rerun()
        else:
            st.session_state.detail_mode = False
            st.session_state.selected_apt_record = None
            st.session_state.map_key_id += 1
            st.rerun()


def _extract_selected_point(map_event: object) -> Optional[Dict]:
    if not map_event:
        return None
    selection = getattr(map_event, "selection", None)
    if selection is None and isinstance(map_event, dict):
        selection = map_event.get("selection")
    if not selection:
        return None
    pts = getattr(selection, "points", None)
    if pts is None and isinstance(selection, dict):
        pts = selection.get("points")
    if pts and len(pts) > 0:
        return pts[0]
    return None


def render_right_workspace(
    df: pd.DataFrame,
    kakao_api_key: str,
    vworld_api_key: str,
    vworld_wmts_ok: bool,
    is_dark: bool,
) -> None:
    top_left_col, top_right_col = st.columns([1, 2])
    with top_left_col:
        notice_html = (
            '<div class="notice-card">'
            '<div>* 직거래 매물 제외 • 단지하나당 아이콘 표시</div>'
            '<div>* 실거래가 기준이므로 현재 호가 및 매물 상태와 다를 수 있습니다.</div>'
            '</div>'
        )
        st.markdown(notice_html, unsafe_allow_html=True)
    with top_right_col:
        sel_gugun = st.session_state.selected_gugun
        if sel_gugun and sel_gugun in BUSAN_GUGUN_INFO:
            region_html = (
                '<div class="region-card">'
                f'<div class="region-card-title">{html.escape(sel_gugun)} 지역 인프라 및 주거 특징</div>'
                f'<div>{html.escape(BUSAN_GUGUN_INFO[sel_gugun]["desc"])}</div>'
                '</div>'
            )
            st.markdown(region_html, unsafe_allow_html=True)
        else:
            region_html = (
                '<div class="region-card">'
                '<div class="region-card-title">부산광역시 전체 권역 탐색 모드</div>'
                '<div>하단 구·군 버튼을 클릭하면 해당 자치구의 핵심 교통·학군·생활 인프라 요약과 지역별 매물을 집중 탐색할 수 있습니다.</div>'
                '</div>'
            )
            st.markdown(region_html, unsafe_allow_html=True)

    df_before_gugun = filter_dataframe(
        df,
        st.session_state.applied_filters,
        selected_gugun=None,
        selected_price_bin=st.session_state.selected_price_bin,
    )
    render_gugun_grid(df_before_gugun)

    filtered_df = filter_dataframe(
        df,
        st.session_state.applied_filters,
        selected_gugun=st.session_state.selected_gugun,
        selected_price_bin=st.session_state.selected_price_bin,
    )

    if filtered_df.empty:
        st.markdown(
            '<div class="empty-state-box">설정한 조건에 부합하는 거래내역이 없습니다. 검색 조건을 변경해 주세요.</div>',
            unsafe_allow_html=True,
        )
        return

    theme_tag = st.session_state.theme_mode

    if st.session_state.detail_mode and st.session_state.selected_apt_record is not None:
        sel_rec = st.session_state.selected_apt_record
        info_col, map_col = st.columns([1, 2])
        with info_col:
            st.markdown('<div class="section-label">선택 단지 상세 실거래 정보</div>', unsafe_allow_html=True)
            st.button(
                "전체 지도로 복귀",
                type="primary",
                use_container_width=True,
                on_click=cb_return_overview,
            )
            render_detail_info_cards(sel_rec)
        with map_col:
            hdr_col1, hdr_col2, hdr_col3 = st.columns([1.6, 1.3, 0.9])
            with hdr_col1:
                st.markdown('<div class="section-label">단지 주변 반경 650m 주요 인프라 상세 지도</div>', unsafe_allow_html=True)

            detail_style_options: Dict[str, str] = {}
            if is_dark:
                detail_style_options["Carto DarkMatter (다크 네온)"] = "carto-darkmatter"
                if vworld_wmts_ok:
                    detail_style_options["브이월드 위성+한글"] = "vworld-satellite"
                    detail_style_options["브이월드 한글지도 (기본)"] = "vworld-base"
                    detail_style_options["브이월드 한글지도 (화이트)"] = "vworld-white"
                detail_style_options["Carto Voyager"] = "carto-voyager"
                detail_style_options["Carto Positron"] = "carto-positron"
                detail_style_options["OpenStreetMap"] = "open-street-map"
            else:
                if vworld_wmts_ok:
                    detail_style_options["브이월드 한글지도 (기본)"] = "vworld-base"
                    detail_style_options["브이월드 한글지도 (화이트)"] = "vworld-white"
                    detail_style_options["브이월드 위성+한글"] = "vworld-satellite"
                detail_style_options["Carto Voyager (권장)"] = "carto-voyager"
                detail_style_options["Carto Positron"] = "carto-positron"
                detail_style_options["Carto DarkMatter (다크)"] = "carto-darkmatter"
                detail_style_options["OpenStreetMap"] = "open-street-map"

            with hdr_col2:
                map_style_label = st.selectbox(
                    "상세 배경 지도",
                    options=list(detail_style_options.keys()),
                    index=0,
                    label_visibility="collapsed",
                    key=f"detail_style_sel_{theme_tag}",
                )
            with hdr_col3:
                show_all_labels = st.checkbox("시설명 모두 표시", value=False)

            selected_map_style = detail_style_options[map_style_label]

            poi_loader = st.empty()
            if kakao_api_key and vworld_api_key:
                loader_source = "카카오 + 브이월드 병행 API"
            elif kakao_api_key:
                loader_source = "카카오 Local API"
            elif vworld_api_key:
                loader_source = "브이월드 API"
            else:
                loader_source = "오픈데이터(OSM)"

            render_snowman_loader(
                poi_loader,
                f"{loader_source}를 통해 선택 단지 주변 반경 650m 6대 인프라를 탐색 중입니다.",
                is_dark,
            )
            poi_df = fetch_nearby_infrastructure(
                round(float(sel_rec["위도"]), 6),
                round(float(sel_rec["경도"]), 6),
                kakao_api_key,
                vworld_api_key,
                radius_m=650,
            )
            poi_loader.empty()

            render_infra_summary_badges(poi_df, is_dark)
            if selected_map_style.startswith("vworld-"):
                fallback_hint = "Carto DarkMatter" if is_dark else "Carto Voyager"
                st.caption(f"브이월드 한글 타일이 브라우저 도메인 제한으로 비어 보이면 우측에서 {fallback_hint}로 전환해 주세요.")
            if poi_df.empty and not kakao_api_key and not vworld_api_key:
                st.info("좌측 사이드바에 카카오 REST API 키 또는 브이월드 인증키를 입력하면 반경 650m 내 6대 인프라가 정확하게 표시됩니다.")

            detail_fig = build_detail_plotly_map(
                sel_rec,
                poi_df,
                vworld_api_key=vworld_api_key,
                style_code=selected_map_style,
                show_all_labels=show_all_labels,
                is_dark=is_dark,
            )
            detail_chart_key = (
                f"detail_map_{st.session_state.detail_map_key_id}_"
                f"{theme_tag}_{selected_map_style}_{int(show_all_labels)}"
            )
            st.plotly_chart(
                detail_fig,
                use_container_width=True,
                config={"scrollZoom": True, "displayModeBar": True},
                key=detail_chart_key,
            )

            st.markdown('<div style="height: 8px;"></div>', unsafe_allow_html=True)

            if not poi_df.empty:
                with st.expander(f"주변 650m 인프라 상세 목록 ({len(poi_df)}곳, 거리순 · 출처 병기)", expanded=False):
                    poi_view = poi_df[["category", "name", "dist_m", "source", "address"]].rename(
                        columns={
                            "category": "구분",
                            "name": "시설명",
                            "dist_m": "직선거리(m)",
                            "source": "데이터 출처",
                            "address": "주소",
                        }
                    )
                    poi_styled = (
                        poi_view.style.set_properties(**{"background-color": "#09142B", "color": "#E2E8F0"})
                        if is_dark
                        else poi_view
                    )
                    st.dataframe(poi_styled, use_container_width=True, hide_index=True, height=250)
    else:
        ov_hdr1, ov_hdr2 = st.columns([3.0, 1.2])
        with ov_hdr1:
            st.markdown('<div class="section-label">조건 부합 아파트 단지 분포 지도 (마커 클릭 시 주변 인프라 확대 모드로 즉시 전환)</div>', unsafe_allow_html=True)

        overview_style_options: Dict[str, str] = {}
        if is_dark:
            overview_style_options["Carto DarkMatter (다크 네온)"] = "carto-darkmatter"
            if vworld_wmts_ok:
                overview_style_options["브이월드 위성+한글"] = "vworld-satellite"
                overview_style_options["브이월드 한글지도 (기본)"] = "vworld-base"
                overview_style_options["브이월드 한글지도 (화이트)"] = "vworld-white"
            overview_style_options["Carto Positron"] = "carto-positron"
            overview_style_options["Carto Voyager"] = "carto-voyager"
        else:
            if vworld_wmts_ok:
                overview_style_options["브이월드 한글지도 (화이트)"] = "vworld-white"
                overview_style_options["브이월드 한글지도 (기본)"] = "vworld-base"
                overview_style_options["브이월드 위성+한글"] = "vworld-satellite"
            overview_style_options["Carto Positron (권장)"] = "carto-positron"
            overview_style_options["Carto Voyager"] = "carto-voyager"
            overview_style_options["Carto DarkMatter (다크)"] = "carto-darkmatter"

        with ov_hdr2:
            ov_style_label = st.selectbox(
                "전체 배경 지도",
                options=list(overview_style_options.keys()),
                index=0,
                label_visibility="collapsed",
                key=f"overview_style_sel_{theme_tag}",
            )
        selected_ov_style = overview_style_options[ov_style_label]

        overview_fig, complex_df = build_overview_plotly_map(
            filtered_df,
            vworld_api_key=vworld_api_key,
            style_code=selected_ov_style,
            is_dark=is_dark,
        )
        map_event = st.plotly_chart(
            overview_fig,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            config={
                "scrollZoom": True,
                "displayModeBar": True,
                "modeBarButtonsToRemove": ["lasso2d", "select2d"],
            },
            key=f"overview_map_{st.session_state.map_key_id}_{theme_tag}_{selected_ov_style}",
        )

        pt = _extract_selected_point(map_event)
        if pt is not None:
            matched_idx: Optional[int] = None
            cd = pt.get("customdata")
            if isinstance(cd, (list, tuple)) and len(cd) >= 3:
                try:
                    matched_idx = int(cd[2])
                except Exception:
                    matched_idx = None
            if matched_idx is None:
                p_idx = pt.get("point_index", pt.get("point_number", pt.get("pointIndex")))
                if p_idx is not None:
                    matched_idx = int(p_idx)
            if matched_idx is None and "lat" in pt and "lon" in pt:
                d_sq = (complex_df["위도"] - float(pt["lat"])) ** 2 + (complex_df["경도"] - float(pt["lon"])) ** 2
                matched_idx = int(d_sq.idxmin())

            if matched_idx is not None and 0 <= matched_idx < len(complex_df):
                st.session_state.selected_apt_record = complex_df.iloc[matched_idx].to_dict()
                st.session_state.detail_mode = True
                st.session_state.prev_selected_rows = []
                st.session_state.table_key_id += 1
                st.session_state.map_key_id += 1
                st.session_state.detail_map_key_id += 1
                st.rerun()

        st.markdown('<div style="height: 6px;"></div>', unsafe_allow_html=True)

        q_col1, q_col2 = st.columns([3.5, 1])
        quick_options = [
            f"[{r.구군}] {r.단지명} ({int(r.거래금액):,}만원 · 거래 {int(r.거래건수)}건)"
            for r in complex_df.itertuples(index=False)
        ]
        with q_col1:
            selected_quick = st.selectbox(
                "빠른 단지 선택",
                options=["지도 마커를 직접 클릭하거나 여기서 단지를 선택하세요..."] + quick_options,
                index=0,
                label_visibility="collapsed",
                key=f"quick_apt_select_{st.session_state.map_key_id}",
            )
        with q_col2:
            if st.button("선택 단지 확대 보기", type="primary", use_container_width=True, key="btn_quick_zoom"):
                if selected_quick in quick_options:
                    q_idx = quick_options.index(selected_quick)
                    st.session_state.selected_apt_record = complex_df.iloc[q_idx].to_dict()
                    st.session_state.detail_mode = True
                    st.session_state.prev_selected_rows = []
                    st.session_state.table_key_id += 1
                    st.session_state.detail_map_key_id += 1
                    st.rerun()

    render_pyeong_price_line_chart(filtered_df, is_dark)
    render_transaction_table(filtered_df, is_dark)


def main() -> None:
    st.set_page_config(
        page_title="부산시 구매 가능 아파트 탐색 대시보드",
        layout="wide",
    )
    init_session_state()
    is_dark = st.session_state.theme_mode == "dark"
    inject_custom_css(is_dark)

    hdr_title_col, hdr_toggle_col = st.columns([6.5, 1.0])
    with hdr_title_col:
        st.markdown('<div class="dashboard-title">부산시 구매 가능 아파트 탐색 대시보드</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="dashboard-subtitle">국토교통부 실거래가 · 카카오 Local API · 브이월드(V-World) 병행 기반 맞춤형 부산 아파트 탐색 시스템</div>',
            unsafe_allow_html=True,
        )
    with hdr_toggle_col:
        toggle_help = (
            "라이트 글로우 블루 모드로 전환"
            if is_dark
            else "다크 네온 모드로 전환"
        )
        st.button(
            "테마 전환",
            key="theme_toggle_switch",
            on_click=cb_toggle_theme,
            help=toggle_help,
        )

    loader_slot = st.empty()
    uploaded_file, kakao_key_input, vworld_key_input, vworld_wmts_ok = render_sidebar(is_dark)

    key_changed = (
        kakao_key_input != st.session_state.kakao_api_key
        or vworld_key_input != st.session_state.vworld_api_key
    )
    if key_changed:
        st.session_state.kakao_api_key = kakao_key_input
        st.session_state.vworld_api_key = vworld_key_input

    target_file_bytes: Optional[bytes] = None
    file_sig: Optional[str] = None

    if uploaded_file is not None:
        if st.session_state.use_sample_data:
            st.session_state.use_sample_data = False
        file_sig = f"{uploaded_file.name}_{uploaded_file.size}"
        if st.session_state.loaded_file_sig != file_sig or st.session_state.raw_parsed_df is None:
            target_file_bytes = uploaded_file.getvalue()
    elif st.session_state.use_sample_data:
        sample_path = _resolve_sample_file_path()
        if not os.path.exists(sample_path):
            st.session_state.use_sample_data = False
            st.error(f"예시 데이터 파일({SAMPLE_FILE_NAME})을 찾을 수 없습니다. 실행 파일과 같은 폴더에 위치시켜 주세요.")
        else:
            file_sig = f"sample_{os.path.basename(sample_path)}_{os.path.getsize(sample_path)}"
            if st.session_state.loaded_file_sig != file_sig or st.session_state.raw_parsed_df is None:
                with open(sample_path, "rb") as sf:
                    target_file_bytes = sf.read()

    if file_sig is not None:
        need_file_parse = st.session_state.loaded_file_sig != file_sig
        need_re_geocode = need_file_parse or (key_changed and st.session_state.raw_parsed_df is not None)

        if need_re_geocode:
            start_ts = time.time()
            if kakao_key_input and vworld_key_input:
                loader_msg = "카카오 Local + 브이월드(V-World) API를 병행하여 정밀 아파트 좌표를 매핑 중입니다."
            elif kakao_key_input:
                loader_msg = "카카오 Local REST API를 통해 아파트 정밀 좌표를 매핑 중입니다."
            elif vworld_key_input:
                loader_msg = "브이월드(V-World) 도로명 지오코딩 API를 통해 아파트 좌표를 매핑 중입니다."
            else:
                loader_msg = "대용량 엑셀 실거래 데이터 전처리 및 기본 좌표 매핑을 수행 중입니다."
            render_snowman_loader(loader_slot, loader_msg, is_dark)
            try:
                if (need_file_parse or st.session_state.raw_parsed_df is None) and target_file_bytes is not None:
                    st.session_state.raw_parsed_df = load_and_preprocess_excel(target_file_bytes)
                    st.session_state.loaded_file_sig = file_sig

                geocoded_df = attach_coordinates(
                    st.session_state.raw_parsed_df,
                    kakao_key_input,
                    vworld_key_input,
                )
                elapsed = time.time() - start_ts
                if elapsed < 0.7:
                    time.sleep(0.7 - elapsed)

                st.session_state.processed_df = geocoded_df
                st.session_state.detail_mode = False
                st.session_state.selected_apt_record = None
                st.session_state.prev_selected_rows = []
                st.session_state.map_key_id += 1
                loader_slot.empty()
                st.rerun()
            except Exception as exc:
                loader_slot.empty()
                st.error(f"데이터 처리 또는 API 연동 중 오류가 발생했습니다: {exc}")
                return

    if st.session_state.processed_df is None:
        title_style = (
            "font-size:1.08rem; font-weight:800; color:#67E8F9; text-shadow:0 0 10px rgba(0,229,255,0.45); margin-bottom:8px;"
            if is_dark
            else "font-size:1.08rem; font-weight:800; color:#1D4ED8; margin-bottom:8px;"
        )
        desc_color = "#CBD5E1" if is_dark else "#475569"
        empty_init_html = (
            '<div class="card-container" style="padding:36px 24px; text-align:center;">'
            f'<div style="{title_style}">'
            '좌측 사이드바에서 부산광역시 아파트 매매 실거래가 XLSX 파일을 업로드하고 카카오·브이월드 API 키를 입력해 주세요.'
            '</div>'
            f'<div style="font-size:0.88rem; color:{desc_color};">'
            '두 API를 병행 입력하면 이중 정밀 지오코딩, 반경 650m 6대 인프라 동시 병합 및 라이트·다크 네온·브이월드 한글 배경 지도가 즉시 활성화됩니다.'
            '</div>'
            '</div>'
        )
        st.markdown(empty_init_html, unsafe_allow_html=True)
        return

    render_right_workspace(
        st.session_state.processed_df,
        st.session_state.kakao_api_key,
        st.session_state.vworld_api_key,
        vworld_wmts_ok,
        is_dark,
    )


if __name__ == "__main__":
    main()
