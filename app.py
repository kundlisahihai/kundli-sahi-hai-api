"""
Kundli Sahi Hai — Unified Vedic Jyotish Cloud API (FastAPI)
Single Source of Astronomical Truth (pyswisseph, Sidereal Lahiri) for:
  1. Website + PWA (kundlisahihai.com)  -> POST /api/preview (fast, ₹0 AI cost)
  2. n8n Workflow A & Report Workflow   -> POST /api/full-kundali (5-tab Hindi Excel + 60-month AI JSON)
  3. Direct Excel Download              -> POST /api/full-kundali/excel
  4. Branded Editable Word (.docx) Draft -> POST /api/generate-report-docx & /api/generate-report-docx/binary
"""
from __future__ import annotations

import base64
import io
import os
import re
import tempfile
import time as _time
from collections import defaultdict
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional

import swisseph as swe
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Mm, Pt, RGBColor
from fastapi import Depends, FastAPI, Header, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel, Field

from commerce_routes import commerce_router
from geo_helper import parse_birth_datetime, resolve_place
from jyotish_engine import (
    NAT_REL,
    SIGN_LORDS,
    SIGNS,
    analyze_chart,
    calc_bhava_chalit,
    calc_panchang,
    calc_planetary_states,
    calc_positions,
    calc_vimshottari_timeline,
    functional_nature,
    get_dasha_at,
    get_dignity,
    get_nakshatra_info,
    varga_longitude,
)
from kundali_excel_generator_hi import build_hindi_workbook

SIGNS_HI = [
    "मेष", "वृषभ", "मिथुन", "कर्क", "सिंह", "कन्या",
    "तुला", "वृश्चिक", "धनु", "मकर", "कुंभ", "मीन",
]
PLANETS_ORDER = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu", "Ketu"]
PLANET_HI = {
    "Lagna": "लग्न", "Sun": "सूर्य", "Moon": "चंद्र", "Mars": "मंगल",
    "Mercury": "बुध", "Jupiter": "बृहस्पति", "Venus": "शुक्र",
    "Saturn": "शनि", "Rahu": "राहु", "Ketu": "केतु",
}

# Locked Brand Constants (Kundli Sahi Hai)
BRAND_NAME = "Kundli Sahi Hai"
BRAND_TAGLINE = "Classical Vedic Jyotish. Zero Fear. Clear Direction."
BRAND_PRODUCT_EN = "Sampurna Vedic Life Report"
BRAND_PRODUCT_HI = "संपूर्ण वैदिक जीवन रिपोर्ट"
BRAND_DESCRIPTION = (
    "A comprehensive personalized report covering life, career, finance, "
    "relationships, planetary periods, timing, remedies, and a 90-day action plan."
)
BRAND_REVIEW_LINE = "2-स्तरीय शास्त्रीय जाँच + ज्योतिषी अंजूश्री बिरला द्वारा व्यक्तिगत अंतिम समीक्षा"
BRAND_SCOPE_LINE = "हमारे 30 प्रमुख महा-प्रश्न + 3 विशेष निजी प्रश्न (30 Master Questions + 3 Personal Questions)"

# Brand Palette (Matches Sample_Report_Kundli_Sahi_Hai.pdf)
HEX_PRIMARY = "7C1D1D"       # Deep Crimson / Maroon
HEX_PRIMARY_DARK = "5A1212"  # Darker Maroon
HEX_ACCENT = "B4832C"        # Classical Gold
HEX_SURFACE = "F7EFE4"       # Warm Parchment
HEX_SURFACE_SOFT = "FBF8F3"  # Soft Cream
HEX_BORDER = "E2D5C3"        # Subtle Sandstone Border
HEX_TEXT = "1F2937"          # Charcoal Body Text
HEX_MUTED = "57534E"         # Warm Muted Gray

RGB_PRIMARY = RGBColor(0x7C, 0x1D, 0x1D)
RGB_PRIMARY_DARK = RGBColor(0x5A, 0x12, 0x12)
RGB_ACCENT = RGBColor(0xB4, 0x83, 0x2C)
RGB_TEXT = RGBColor(0x1F, 0x29, 0x37)
RGB_MUTED = RGBColor(0x57, 0x53, 0x4E)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

API_KEY = os.getenv("API_KEY", "").strip()
REQUIRE_KEY_ON_PREVIEW = os.getenv("REQUIRE_KEY_ON_PREVIEW", "false").lower() == "true"
ALLOWED_ORIGINS_RAW = os.getenv(
    "ALLOWED_ORIGINS",
    "https://kundlisahihai.com,https://www.kundlisahihai.com,https://kundlisahihai.in,https://kundlisahihai-website.onrender.com,http://localhost:3000,http://localhost:5173",
)
ALLOWED_ORIGINS = [o.strip() for o in ALLOWED_ORIGINS_RAW.split(",") if o.strip()]

app = FastAPI(
    title="Kundli Sahi Hai — Vedic Jyotish API",
    description=(
        "Single-source Swiss Ephemeris (Sidereal Lahiri) engine powering Website preview, "
        "n8n multi-AI drafts (60-month / 5-year planner), 5-tab Hindi Excel workbooks, "
        "and branded editable Word (.docx) Sampurna Vedic Life Reports."
    ),
    version="1.2.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS if "*" not in ALLOWED_ORIGINS else ["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(commerce_router)


# Lightweight per-IP sliding-window rate limiter (protects against abuse/spam)
_RATE_BUCKETS: Dict[str, List[float]] = defaultdict(list)
RATE_LIMIT_PREVIEW_PER_MIN = int(os.getenv("RATE_LIMIT_PREVIEW_PER_MIN", "30"))
RATE_LIMIT_FULL_PER_MIN = int(os.getenv("RATE_LIMIT_FULL_PER_MIN", "20"))


def _check_rate_limit(request: Request, bucket_prefix: str, max_per_min: int):
    client_ip = request.headers.get("x-forwarded-for", "").split(",")[0].strip() or (
        request.client.host if request.client else "unknown"
    )
    key = f"{bucket_prefix}:{client_ip}"
    now_ts = _time.time()
    window_start = now_ts - 60.0
    hits = [t for t in _RATE_BUCKETS[key] if t > window_start]
    if len(hits) >= max_per_min:
        raise HTTPException(status_code=429, detail="Too many requests. Please wait a minute and try again.")
    hits.append(now_ts)
    _RATE_BUCKETS[key] = hits


def rate_limit_preview(request: Request):
    _check_rate_limit(request, "preview", RATE_LIMIT_PREVIEW_PER_MIN)


def rate_limit_full(request: Request):
    _check_rate_limit(request, "full", RATE_LIMIT_FULL_PER_MIN)


def verify_api_key(x_api_key: Optional[str] = Header(default=None)):
    if API_KEY and x_api_key != API_KEY:
        raise HTTPException(status_code=401, detail="Invalid or missing x-api-key header.")


def verify_preview_key(x_api_key: Optional[str] = Header(default=None)):
    if REQUIRE_KEY_ON_PREVIEW and API_KEY and x_api_key != API_KEY:
        raise HTTPException(status_code=401, detail="Invalid or missing x-api-key header.")


class KundaliRequest(BaseModel):
    name: str = Field(..., example="Jaykishan Birla")
    dob: str = Field(..., description="YYYY-MM-DD or DD/MM/YYYY or '14 Feb 1980'", example="1980-02-14")
    tob: str = Field(..., description="HH:MM, HH:MM:SS, or '02:09:30 PM'", example="14:09:30")
    place: str = Field(..., description="City or 'City, State'", example="Sikar, Rajasthan")
    lat: Optional[float] = Field(default=None, example=27.6094)
    lon: Optional[float] = Field(default=None, example=75.1398)
    tz_offset: Optional[float] = Field(default=None, description="UTC offset in hours (India = 5.5)", example=5.5)
    start_year: Optional[int] = Field(default=None, description="10-year planner start year (defaults to current year)")
    ticket_id: Optional[str] = Field(default=None, example="KSH-20261230-001")
    question: Optional[str] = Field(default=None, example="मेरा अगला 2 साल करियर कैसा रहेगा?")
    preferred_language: Optional[str] = Field(default="Hindi", example="Hindi")


class ReportDocxRequest(BaseModel):
    ticket_id: Optional[str] = Field(default=None, example="KSH-RPT-20261231-001")
    client_name: str = Field(..., example="प्रतिनिधि जातक")
    dob: Optional[str] = Field(default="", example="14.02.1980")
    tob: Optional[str] = Field(default="", example="14:09")
    place: Optional[str] = Field(default="", example="Sikar, Rajasthan")
    report_generation_date: Optional[str] = Field(default=None, example="31.12.2026")
    preferred_language: Optional[str] = Field(default="Hindi", example="Hindi")
    full_report_draft: str = Field(..., description="Full Markdown draft merged from Claude Part 1 + Part 2")
    audit_note_for_admin: Optional[str] = Field(default=None, description="Optional internal QA note from ChatGPT Auditor")
    include_audit_page: bool = Field(
        default=False,
        description="When true, appends internal reviewer audit note on a clearly marked final page.",
    )
    report_title: Optional[str] = Field(default=BRAND_PRODUCT_EN)
    report_title_hi: Optional[str] = Field(default=BRAND_PRODUCT_HI)
    lagna: Optional[str] = Field(default=None, example="Mithuna (Gemini)")
    moon_sign: Optional[str] = Field(default=None, example="Makara (Capricorn)")
    moon_nakshatra: Optional[str] = Field(default=None, example="Shravana Pada 2")
    current_dasha: Optional[str] = Field(default=None, example="Jupiter - Saturn - Mercury")


def _safe_filename(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", text.strip()).strip("_")
    return cleaned or "Client"


def _format_deg(deg: float) -> str:
    d = int(deg)
    m = int((deg - d) * 60)
    return f"{d:02d}°{m:02d}'"


def _find_solar_return_jd(natal_sun_lon: float, target_year: int, birth_month: int, birth_day: int) -> float:
    """Find exact Julian Day (UT) when Sidereal Lahiri Sun returns to natal_sun_lon in target_year."""
    swe.set_sid_mode(swe.SIDM_LAHIRI)
    jd = swe.julday(target_year, birth_month, min(birth_day, 28), 12.0)
    for _ in range(12):
        sun_lon = swe.calc_ut(jd, swe.SUN, swe.FLG_SIDEREAL | swe.FLG_SWIEPH)[0][0]
        diff = (natal_sun_lon - sun_lon + 180.0) % 360.0 - 180.0
        if abs(diff) < 1e-5:
            break
        jd += diff / 0.985647
    return jd


@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "service": "Kundli Sahi Hai Vedic Jyotish API",
        "version": "1.2.0",
        "tagline": BRAND_TAGLINE,
        "ayanamsa": "Sidereal Lahiri (Swiss Ephemeris)",
        "planner_horizon_months": 60,
        "endpoints": [
            "/api/preview",
            "/api/full-kundali",
            "/api/full-kundali/excel",
            "/api/generate-report-docx",
            "/api/generate-report-docx/binary",
            "/api/catalog",
            "/api/pricing/quote",
            "/api/orders/create",
            "/api/orders/verify-payment",
        ],
    }


@app.post("/api/preview", dependencies=[Depends(verify_preview_key), Depends(rate_limit_preview)])
def kundali_preview(req: KundaliRequest) -> Dict[str, Any]:
    """
    Fast (<0.3s) front-end Kundali & Dasha preview for kundlisahihai.com.
    Computes D1 Lagna, D9 Navamsa, Planetary Table (with exalted/debilitated/vargottama/combust/retro),
    Live Transit (Gochar), Shadbala Ranking, Ashtakavarga (SAV + BAV), Panchadha Maitri,
    Panchang, Current Mahadasha/Antardasha/Pratyantardasha, and Mahadasha Timeline.
    """
    try:
        birth_dt = parse_birth_datetime(req.dob, req.tob)
        lat, lon, tz_offset, resolved_place = resolve_place(req.place, req.lat, req.lon, req.tz_offset)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    data = analyze_chart(req.name, birth_dt, tz_offset, resolved_place, lat, lon)
    pos = data["pos"]
    chalit = data["chalit"]
    states = data["states"]
    panchang = data["panchang"]
    timeline = data["timeline"]

    now = datetime.now()
    cur_md, cur_ad, cur_pd = get_dasha_at(timeline, now)

    md_blocks: List[Dict[str, Any]] = []
    for t_md, _, _, s_dt, e_dt in timeline:
        if not md_blocks or md_blocks[-1]["planet"] != t_md:
            md_blocks.append({
                "planet": t_md,
                "planet_hi": PLANET_HI.get(t_md, t_md),
                "start": s_dt.strftime("%Y-%m-%d"),
                "end": e_dt.strftime("%Y-%m-%d"),
            })
        else:
            md_blocks[-1]["end"] = e_dt.strftime("%Y-%m-%d")

    cur_md_antardashas: List[Dict[str, Any]] = []
    for t_md, t_ad, _, s_dt, e_dt in timeline:
        if t_md != cur_md:
            continue
        if not cur_md_antardashas or cur_md_antardashas[-1]["planet"] != t_ad:
            cur_md_antardashas.append({
                "planet": t_ad,
                "planet_hi": PLANET_HI.get(t_ad, t_ad),
                "start": s_dt.strftime("%Y-%m-%d"),
                "end": e_dt.strftime("%Y-%m-%d"),
                "is_current": t_ad == cur_ad,
            })
        else:
            cur_md_antardashas[-1]["end"] = e_dt.strftime("%Y-%m-%d")

    lagna_sign = pos["Lagna"]["sign"]
    moon_sign = pos["Moon"]["sign"]
    d9_lagna_sign, _ = varga_longitude(pos["Lagna"]["lon"], 9)

    d1_houses: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    d9_houses: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    planets_table: List[Dict[str, Any]] = []

    for p in PLANETS_ORDER:
        info = pos[p]
        s_idx_p = info["sign"]
        h_num = info["house"]
        d1_houses[h_num].append(p)
        d9_s, _ = varga_longitude(info["lon"], 9)
        d9_h = ((d9_s - d9_lagna_sign) % 12) + 1
        d9_houses[d9_h].append(p)
        fn_cat, _ = functional_nature(lagna_sign, p)
        dig = get_dignity(p, s_idx_p)
        is_exalted = "exalt" in dig.lower()
        is_debilitated = "debil" in dig.lower()
        is_vargottama = (s_idx_p == d9_s)
        is_combust = bool(states[p].get("combust", False))

        planets_table.append({
            "planet": p,
            "planet_hi": PLANET_HI.get(p, p),
            "sign": SIGNS[s_idx_p],
            "sign_hi": SIGNS_HI[s_idx_p],
            "sign_num": s_idx_p + 1,
            "degree": _format_deg(info["deg"]),
            "deg_int": int(info["deg"]),
            "house": h_num,
            "chalit_house": chalit[p]["chalit_house"],
            "chalit_shifted": chalit[p]["shifted"],
            "nakshatra": info["nak"]["name"],
            "pada": info["nak"]["pada"],
            "nakshatra_lord": info["nak"]["lord"],
            "dignity": dig,
            "is_exalted": is_exalted,
            "is_debilitated": is_debilitated,
            "vargottama": is_vargottama,
            "combust": is_combust,
            "retrograde": bool(info["retro"]),
            "state": states[p]["summary"],
            "functional_nature": fn_cat,
            "d9_sign": SIGNS[d9_s],
            "d9_sign_hi": SIGNS_HI[d9_s],
            "d9_house": d9_h,
        })

    # Live Transit (Gochar) at current timestamp
    now_ut = now.hour + now.minute / 60.0 + now.second / 3600.0 - tz_offset
    jd_now = swe.julday(now.year, now.month, now.day, now_ut)
    t_pos, _, _ = calc_positions(jd_now, lat, lon)
    t_states = calc_planetary_states(t_pos)
    t_houses_lagna: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    t_houses_moon: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    transit_planets: List[Dict[str, Any]] = []

    for p in PLANETS_ORDER:
        t_info = t_pos[p]
        ts = t_info["sign"]
        td9, _ = varga_longitude(t_info["lon"], 9)
        h_from_lagna = ((ts - lagna_sign) % 12) + 1
        h_from_moon = ((ts - moon_sign) % 12) + 1
        t_houses_lagna[h_from_lagna].append(p)
        t_houses_moon[h_from_moon].append(p)
        t_dig = get_dignity(p, ts)
        transit_planets.append({
            "planet": p,
            "planet_hi": PLANET_HI.get(p, p),
            "sign": SIGNS[ts],
            "sign_hi": SIGNS_HI[ts],
            "sign_num": ts + 1,
            "degree": _format_deg(t_info["deg"]),
            "deg_int": int(t_info["deg"]),
            "house_from_lagna": h_from_lagna,
            "house_from_moon": h_from_moon,
            "nakshatra": t_info["nak"]["name"],
            "pada": t_info["nak"]["pada"],
            "dignity": t_dig,
            "is_exalted": "exalt" in t_dig.lower(),
            "is_debilitated": "debil" in t_dig.lower(),
            "vargottama": (ts == td9),
            "combust": bool(t_states[p].get("combust", False)),
            "retrograde": bool(t_info["retro"]),
        })

    # Shadbala Ranking ONLY (1st to 7th strongest)
    shadbala_sorted = sorted(
        data["shadbala"].items(),
        key=lambda kv: (kv[1]["ratio"], kv[1]["rupas"]),
        reverse=True,
    )
    shadbala_ranking = []
    for idx_r, (p_name, sb) in enumerate(shadbala_sorted, start=1):
        shadbala_ranking.append({
            "rank": idx_r,
            "planet": p_name,
            "planet_hi": PLANET_HI.get(p_name, p_name),
            "rupas": round(float(sb["rupas"]), 2),
            "ratio": round(float(sb["ratio"]), 2),
        })

    # Full interactive 3-level Dasha Tree (MD -> AD -> PD)
    dasha_tree: List[Dict[str, Any]] = []
    for t_md, t_ad, t_pd, s_dt, e_dt in timeline:
        s_str = s_dt.strftime("%Y-%m-%d")
        e_str = e_dt.strftime("%Y-%m-%d")
        if not dasha_tree or dasha_tree[-1]["planet"] != t_md:
            dasha_tree.append({
                "planet": t_md,
                "planet_hi": PLANET_HI.get(t_md, t_md),
                "start": s_str,
                "end": e_str,
                "antardashas": [],
            })
        else:
            dasha_tree[-1]["end"] = e_str
        ad_list = dasha_tree[-1]["antardashas"]
        if not ad_list or ad_list[-1]["planet"] != t_ad:
            ad_list.append({
                "planet": t_ad,
                "planet_hi": PLANET_HI.get(t_ad, t_ad),
                "start": s_str,
                "end": e_str,
                "pratyantardashas": [],
            })
        else:
            ad_list[-1]["end"] = e_str
        ad_list[-1]["pratyantardashas"].append({
            "planet": t_pd,
            "planet_hi": PLANET_HI.get(t_pd, t_pd),
            "start": s_str,
            "end": e_str,
        })

    # Friendship (Panchadha Maitri + Natural) for 7 classical planets
    seven_planets = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn"]
    friendship_panchadha = {
        p: {q: data["panchadha"][p][q] for q in seven_planets}
        for p in seven_planets
    }
    friendship_natural = {
        p: {q: NAT_REL[p][q] for q in seven_planets}
        for p in seven_planets
    }

    # Exact Sidereal Solar Return (Varshaphal / Varsha Kundali) + Muntha
    completed_years = now.year - birth_dt.year - ((now.month, now.day) < (birth_dt.month, birth_dt.day))
    completed_years = max(0, completed_years)
    varsha_year = birth_dt.year + completed_years
    jd_sr = _find_solar_return_jd(pos["Sun"]["lon"], varsha_year, birth_dt.month, birth_dt.day)
    sr_y, sr_m, sr_d, sr_ut_h = swe.revjul(jd_sr)
    sr_dt_local = datetime(sr_y, sr_m, sr_d) + timedelta(hours=sr_ut_h + tz_offset)
    v_pos, _, _ = calc_positions(jd_sr, lat, lon)
    v_states = calc_planetary_states(v_pos)
    v_lagna_sign = v_pos["Lagna"]["sign"]

    # Muntha advances 1 sign per completed year from Natal Lagna
    muntha_sign = (lagna_sign + completed_years) % 12
    muntha_house = ((muntha_sign - v_lagna_sign) % 12) + 1
    muntha_lord = SIGN_LORDS[muntha_sign]

    v_houses: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    v_planets: List[Dict[str, Any]] = []
    for p in PLANETS_ORDER:
        vi = v_pos[p]
        vs = vi["sign"]
        vh = vi["house"]
        v_houses[vh].append(p)
        vd9, _ = varga_longitude(vi["lon"], 9)
        v_dig = get_dignity(p, vs)
        v_planets.append({
            "planet": p,
            "planet_hi": PLANET_HI.get(p, p),
            "sign": SIGNS[vs],
            "sign_hi": SIGNS_HI[vs],
            "sign_num": vs + 1,
            "degree": _format_deg(vi["deg"]),
            "deg_int": int(vi["deg"]),
            "house": vh,
            "nakshatra": vi["nak"]["name"],
            "pada": vi["nak"]["pada"],
            "dignity": v_dig,
            "is_exalted": "exalt" in v_dig.lower(),
            "is_debilitated": "debil" in v_dig.lower(),
            "vargottama": (vs == vd9),
            "combust": bool(v_states[p].get("combust", False)),
            "retrograde": bool(vi["retro"]),
        })
    v_houses[muntha_house].append("Muntha")

    varshaphal = {
        "running_year_number": completed_years + 1,
        "completed_years": completed_years,
        "varsha_year": f"{varsha_year}-{varsha_year + 1}",
        "varshapravesh_datetime": sr_dt_local.strftime("%Y-%m-%d %H:%M:%S"),
        "varsha_lagna": {
            "sign": SIGNS[v_lagna_sign],
            "sign_hi": SIGNS_HI[v_lagna_sign],
            "sign_num": v_lagna_sign + 1,
            "degree": _format_deg(v_pos["Lagna"]["deg"]),
        },
        "muntha": {
            "sign": SIGNS[muntha_sign],
            "sign_hi": SIGNS_HI[muntha_sign],
            "sign_num": muntha_sign + 1,
            "house": muntha_house,
            "lord": muntha_lord,
            "lord_hi": PLANET_HI.get(muntha_lord, muntha_lord),
        },
        "houses": v_houses,
        "planets": v_planets,
    }

    return {
        "meta": {
            "name": req.name,
            "birth_datetime": birth_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "place": resolved_place,
            "lat": round(lat, 5),
            "lon": round(lon, 5),
            "tz_offset": tz_offset,
        },
        "summary": {
            "lagna": {"sign": SIGNS[lagna_sign], "sign_hi": SIGNS_HI[lagna_sign], "sign_num": lagna_sign + 1, "degree": _format_deg(pos["Lagna"]["deg"])},
            "moon_sign": {"sign": SIGNS[moon_sign], "sign_hi": SIGNS_HI[moon_sign], "sign_num": moon_sign + 1},
            "sun_sign": {"sign": SIGNS[pos["Sun"]["sign"]], "sign_hi": SIGNS_HI[pos["Sun"]["sign"]], "sign_num": pos["Sun"]["sign"] + 1},
            "nakshatra": f"{pos['Moon']['nak']['name']} (Pada {pos['Moon']['nak']['pada']})",
            "d9_lagna": {"sign": SIGNS[d9_lagna_sign], "sign_hi": SIGNS_HI[d9_lagna_sign], "sign_num": d9_lagna_sign + 1},
        },
        "panchang": {
            "vara": panchang["vara"],
            "tithi": panchang["tithi"],
            "yoga": panchang["yoga"],
            "karana": panchang["karana"],
            "dagdha_rashis": panchang.get("dagdha_rashis", []),
        },
        "current_dasha": {
            "as_of": now.strftime("%Y-%m-%d"),
            "mahadasha": cur_md,
            "mahadasha_hi": PLANET_HI.get(cur_md, cur_md),
            "antardasha": cur_ad,
            "antardasha_hi": PLANET_HI.get(cur_ad, cur_ad),
            "pratyantardasha": cur_pd,
            "pratyantardasha_hi": PLANET_HI.get(cur_pd, cur_pd),
        },
        "current_md_antardashas": cur_md_antardashas,
        "mahadasha_timeline": md_blocks,
        "dasha_tree": dasha_tree,
        "charts": {
            "d1_lagna_sign_num": lagna_sign + 1,
            "d1_houses": d1_houses,
            "d9_lagna_sign_num": d9_lagna_sign + 1,
            "d9_houses": d9_houses,
        },
        "planets": planets_table,
        "transit": {
            "as_of": now.strftime("%Y-%m-%d %H:%M"),
            "lagna_sign_num": lagna_sign + 1,
            "moon_sign_num": moon_sign + 1,
            "houses_from_lagna": t_houses_lagna,
            "houses_from_moon": t_houses_moon,
            "planets": transit_planets,
        },
        "shadbala_ranking": shadbala_ranking,
        "ashtakavarga": {
            "sav_by_sign": data["sav"],
            "sav_total": sum(data["sav"]),
            "bav_by_planet": data["bav"],
        },
        "friendship": {
            "planets": seven_planets,
            "panchadha": friendship_panchadha,
            "natural": friendship_natural,
            "tatkalika": {p: data["tatkalika"][p] for p in seven_planets},
        },
        "varshaphal": varshaphal,
    }


def _build_ai_brief_json(data: Dict[str, Any], req: KundaliRequest) -> Dict[str, Any]:
    """
    Compact, high-signal structured JSON for Gemini (16 books), Claude & ChatGPT.
    Includes full 60-month (5-year) forward planner starting from the current month
    (plus backward-compatible 36-month alias `upcoming_3yr_planner`).
    """
    pos = data["pos"]
    lagna_sign = pos["Lagna"]["sign"]
    d9 = data["vargas"][9]
    d10 = data["vargas"][10]

    now = datetime.now()
    cur_md, cur_ad, cur_pd = get_dasha_at(data["timeline"], now)

    planets_brief = {}
    for p in PLANETS_ORDER:
        info = pos[p]
        sb = data["shadbala"].get(p, {})
        fn_cat, _ = functional_nature(lagna_sign, p)
        planets_brief[p] = {
            "sign": SIGNS[info["sign"]],
            "deg": _format_deg(info["deg"]),
            "house": info["house"],
            "chalit_house": data["chalit"][p]["chalit_house"],
            "dignity": get_dignity(p, info["sign"]),
            "retro": bool(info["retro"]),
            "nakshatra": f"{info['nak']['name']} P{info['nak']['pada']} ({info['nak']['lord']})",
            "shadbala_ratio": sb.get("ratio", "n/a"),
            "state": data["states"][p]["summary"],
            "functional_nature": fn_cat,
            "d9_sign": SIGNS[d9[p]["sign"]],
            "d9_house": d9[p]["house"],
            "d10_sign": SIGNS[d10[p]["sign"]],
            "d10_house": d10[p]["house"],
        }

    # House-wise SAV ordered H1..H12
    sav_houses = {f"H{h}": data["sav"][(lagna_sign + h - 1) % 12] for h in range(1, 13)}

    active_yogas_doshas = [
        {"name": y[0], "category": y[1], "status": y[2], "details": y[3]}
        for y in data["yogas_doshas"]
        if "Absent" not in y[2] and "Not Needed" not in y[2]
    ]

    # Full 60-month (5-year) forward planner starting from current month when start_year is omitted
    if req.start_year is None:
        cur_ym = (now.year, now.month)
        forward_rows = [
            row for row in data["planner"]
            if (row["month_dt"].year, row["month_dt"].month) >= cur_ym
        ]
    else:
        forward_rows = list(data["planner"])

    planner_5yr = [
        {
            "month": row["month_dt"].strftime("%Y-%m"),
            "dasha": f"{row['md']['planet']}-{row['ad']['planet']}-{row['pd']['planet']}",
            "changes": row["changes"],
            "avg_score": row["avg_score"],
            "verdict": row["verdict"],
            "sade_sati": row["sade_sati_str"],
            "double_transit": row["double_transit_str"],
        }
        for row in forward_rows[:60]
    ]

    report_window = (
        {"from": planner_5yr[0]["month"], "to": planner_5yr[-1]["month"], "months": len(planner_5yr)}
        if planner_5yr
        else {"from": "", "to": "", "months": 0}
    )

    return {
        "client": {
            "ticket_id": req.ticket_id or "",
            "name": data["name"],
            "birth_datetime": data["birth_dt"].strftime("%Y-%m-%d %H:%M:%S"),
            "place": data["place"],
            "lat": round(data["lat"], 5),
            "lon": round(data["lon"], 5),
            "tz_offset": data["tz_offset"],
            "preferred_language": req.preferred_language or "Hindi",
            "question": req.question or "",
        },
        "core_chart": {
            "lagna": f"{SIGNS[lagna_sign]} {_format_deg(pos['Lagna']['deg'])}",
            "moon_sign": SIGNS[pos["Moon"]["sign"]],
            "moon_nakshatra": f"{pos['Moon']['nak']['name']} Pada {pos['Moon']['nak']['pada']}",
            "d9_lagna": SIGNS[d9["Lagna"]["sign"]],
            "d10_lagna": SIGNS[d10["Lagna"]["sign"]],
            "current_dasha": f"{cur_md} - {cur_ad} - {cur_pd}",
            "panchang": {
                "vara": data["panchang"]["vara"],
                "tithi": data["panchang"]["tithi"],
                "yoga": data["panchang"]["yoga"],
                "karana": data["panchang"]["karana"],
            },
            "karakamsa": data["karakamsa"],
            "jaimini_karakas": [
                {"code": k["code"], "role": k["role"], "planet": k["planet"], "deg": round(k["deg"], 2)}
                for k in data["jaimini_karakas"]
            ],
        },
        "planets": planets_brief,
        "sav_houses": sav_houses,
        "sav_total": sum(data["sav"]),
        "active_yogas_and_doshas": active_yogas_doshas,
        "planner_window": report_window,
        "upcoming_5yr_planner": planner_5yr,
        "upcoming_3yr_planner": planner_5yr[:36],
    }


@app.post("/api/full-kundali", dependencies=[Depends(verify_api_key), Depends(rate_limit_full)])
def full_kundali(req: KundaliRequest) -> Dict[str, Any]:
    """
    Post-payment endpoint for n8n Workflow A & Sampurna Vedic Life Report Workflow.
    Returns:
      - ai_brief_json: Compact structured Vedic Jyotish JSON with 60-month (5-year) forward planner
      - excel_filename: Ready filename for Google Drive upload
      - excel_base64: Base64-encoded 5-tab 100% color-coded Hindi Excel workbook
    """
    try:
        birth_dt = parse_birth_datetime(req.dob, req.tob)
        lat, lon, tz_offset, resolved_place = resolve_place(req.place, req.lat, req.lon, req.tz_offset)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    start_year = req.start_year or datetime.now().year
    data = analyze_chart(req.name, birth_dt, tz_offset, resolved_place, lat, lon, start_year=start_year)

    prefix = f"{_safe_filename(req.ticket_id)}_" if req.ticket_id else ""
    excel_filename = f"{prefix}{_safe_filename(req.name)}_Kundali_Hindi.xlsx"

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_path = tmp.name

    try:
        build_hindi_workbook(data, tmp_path)
        with open(tmp_path, "rb") as fh:
            excel_bytes = fh.read()
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    return {
        "status": "ok",
        "excel_filename": excel_filename,
        "excel_mime_type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "excel_size_bytes": len(excel_bytes),
        "excel_base64": base64.b64encode(excel_bytes).decode("ascii"),
        "ai_brief_json": _build_ai_brief_json(data, req),
    }


@app.post("/api/full-kundali/excel", dependencies=[Depends(verify_api_key), Depends(rate_limit_full)])
def full_kundali_excel_binary(req: KundaliRequest):
    """Returns the 5-tab full-Hindi Excel workbook directly as a binary .xlsx download."""
    try:
        birth_dt = parse_birth_datetime(req.dob, req.tob)
        lat, lon, tz_offset, resolved_place = resolve_place(req.place, req.lat, req.lon, req.tz_offset)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    start_year = req.start_year or datetime.now().year
    data = analyze_chart(req.name, birth_dt, tz_offset, resolved_place, lat, lon, start_year=start_year)

    prefix = f"{_safe_filename(req.ticket_id)}_" if req.ticket_id else ""
    excel_filename = f"{prefix}{_safe_filename(req.name)}_Kundali_Hindi.xlsx"

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_path = tmp.name

    try:
        build_hindi_workbook(data, tmp_path)
        with open(tmp_path, "rb") as fh:
            excel_bytes = fh.read()
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{excel_filename}"'},
    )


# ==============================================================================
# BRANDED EDITABLE WORD (.docx) DRAFT GENERATOR FOR SAMPURNA VEDIC LIFE REPORT
# ==============================================================================

def _set_run_font(run, font_name: str = "Noto Sans Devanagari", size_pt: Optional[float] = None,
                  bold: Optional[bool] = None, italic: Optional[bool] = None,
                  color: Optional[RGBColor] = None):
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def _set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, border_color: str = HEX_BORDER, sz: str = "4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        if spec is None:
            el.set(qn("w:val"), "none")
        else:
            color, sz = spec
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def _set_paragraph_bottom_border(paragraph, color: str = HEX_ACCENT, sz: str = "8"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def _prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _add_page_number_field(paragraph, field_name: str, font_size: float = 8.5, color: RGBColor = RGB_MUTED):
    run_begin = paragraph.add_run()
    _set_run_font(run_begin, size_pt=font_size, color=color)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run_begin._r.append(fld_begin)

    run_instr = paragraph.add_run()
    _set_run_font(run_instr, size_pt=font_size, color=color)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    run_instr._r.append(instr)

    run_sep = paragraph.add_run()
    _set_run_font(run_sep, size_pt=font_size, color=color)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run_sep._r.append(fld_sep)

    run_end = paragraph.add_run()
    _set_run_font(run_end, size_pt=font_size, color=color)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


_INLINE_TOKEN_RE = re.compile(r"(\*\*[^*]+\*\*|__[^_]+__|\*[^*\n]+\*|`[^`\n]+`)")


def _add_formatted_runs(paragraph, text: str, base_size: float = 11.0,
                        base_color: RGBColor = RGB_TEXT, base_bold: bool = False):
    """Parse inline **bold**, *italic*, and `code` spans cleanly into styled Word runs."""
    pos = 0
    for match in _INLINE_TOKEN_RE.finditer(text):
        if match.start() > pos:
            r = paragraph.add_run(text[pos:match.start()])
            _set_run_font(r, size_pt=base_size, bold=base_bold, color=base_color)
        token = match.group(0)
        if (token.startswith("**") and token.endswith("**")) or (token.startswith("__") and token.endswith("__")):
            r = paragraph.add_run(token[2:-2])
            _set_run_font(r, size_pt=base_size, bold=True, color=base_color)
        elif token.startswith("*") and token.endswith("*"):
            r = paragraph.add_run(token[1:-1])
            _set_run_font(r, size_pt=base_size, bold=base_bold, italic=True, color=base_color)
        elif token.startswith("`") and token.endswith("`"):
            r = paragraph.add_run(token[1:-1])
            _set_run_font(r, font_name="Consolas", size_pt=max(9.5, base_size - 0.5), bold=base_bold, color=RGB_PRIMARY_DARK)
        pos = match.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        _set_run_font(r, size_pt=base_size, bold=base_bold, color=base_color)


def _add_callout_box(doc: Document, lines: List[str], border_hex: str = HEX_ACCENT, fill_hex: str = HEX_SURFACE):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    cell = tbl.cell(0, 0)
    _set_cell_shading(cell, fill_hex)
    _set_cell_margins(cell, top=110, bottom=110, left=180, right=160)
    _set_cell_borders(
        cell,
        top=(HEX_BORDER, 4),
        bottom=(HEX_BORDER, 4),
        right=(HEX_BORDER, 4),
        left=(border_hex, 24),
    )
    _prevent_row_split(tbl.rows[0])

    first = True
    for raw_line in lines:
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.25
        _add_formatted_runs(p, raw_line.strip(), base_size=10.5, base_color=RGB_TEXT)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _add_markdown_table(doc: Document, table_lines: List[str]):
    parsed_rows: List[List[str]] = []
    for idx, line in enumerate(table_lines):
        stripped = line.strip().strip("|")
        cells = [c.strip() for c in stripped.split("|")]
        # Skip markdown separator row like |---|---|
        if idx == 1 and all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in cells if c):
            continue
        parsed_rows.append(cells)

    if not parsed_rows:
        return

    num_cols = max(len(r) for r in parsed_rows)
    if num_cols == 0:
        return

    tbl = doc.add_table(rows=len(parsed_rows), cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    _set_table_borders(tbl, HEX_BORDER, sz="4")

    for r_idx, row_vals in enumerate(parsed_rows):
        row = tbl.rows[r_idx]
        _prevent_row_split(row)
        is_header = (r_idx == 0)
        if is_header:
            _repeat_header_row(row)
        for c_idx in range(num_cols):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            _set_cell_margins(cell, top=80, bottom=80, left=105, right=105)
            if is_header:
                _set_cell_shading(cell, HEX_PRIMARY)
            elif r_idx % 2 == 1:
                _set_cell_shading(cell, "FFFFFF")
            else:
                _set_cell_shading(cell, HEX_SURFACE_SOFT)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.15
            _add_formatted_runs(
                p,
                val,
                base_size=10.0,
                base_color=RGB_WHITE if is_header else RGB_TEXT,
                base_bold=is_header,
            )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)


def build_branded_report_docx(req: ReportDocxRequest) -> bytes:
    """
    Generates a cleanly styled, 100% editable Microsoft Word (.docx) draft
    for the Kundli Sahi Hai — Sampurna Vedic Life Report.
    """
    doc = Document()

    # Configure A4 page geometry
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True

    # Base Normal style
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Noto Sans Devanagari"
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGB_TEXT

    # Running Header (Pages 2+)
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_after = Pt(4)
    _set_paragraph_bottom_border(hp, color=HEX_ACCENT, sz="6")
    hr1 = hp.add_run(f"{BRAND_NAME}  |  {req.report_title or BRAND_PRODUCT_EN}  •  ")
    _set_run_font(hr1, size_pt=8.5, bold=True, color=RGB_PRIMARY)
    hr2 = hp.add_run(BRAND_TAGLINE)
    _set_run_font(hr2, size_pt=8.0, italic=True, color=RGB_MUTED)

    # Running Footer (Pages 2+)
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp.paragraph_format.space_before = Pt(4)
    fr_left = fp.add_run("kundlisahihai.com  •  अंजूश्री बिरला द्वारा समीक्षित    |    पृष्ठ ")
    _set_run_font(fr_left, size_pt=8.5, color=RGB_MUTED)
    _add_page_number_field(fp, "PAGE", font_size=8.5, color=RGB_PRIMARY)
    fr_mid = fp.add_run(" / ")
    _set_run_font(fr_mid, size_pt=8.5, color=RGB_MUTED)
    _add_page_number_field(fp, "NUMPAGES", font_size=8.5, color=RGB_PRIMARY)

    # ------------------------------------------------------------------
    # COVER PAGE
    # ------------------------------------------------------------------
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_cell = banner_tbl.cell(0, 0)
    _set_cell_shading(banner_cell, HEX_SURFACE)
    _set_cell_margins(banner_cell, top=180, bottom=180, left=220, right=220)
    _set_cell_borders(
        banner_cell,
        top=(HEX_PRIMARY, 30),
        bottom=(HEX_ACCENT, 14),
        left=None,
        right=None,
    )
    bp1 = banner_cell.paragraphs[0]
    bp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp1.paragraph_format.space_before = Pt(2)
    bp1.paragraph_format.space_after = Pt(4)
    r_brand = bp1.add_run(BRAND_NAME.upper())
    _set_run_font(r_brand, size_pt=22, bold=True, color=RGB_PRIMARY)

    bp2 = banner_cell.add_paragraph()
    bp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp2.paragraph_format.space_before = Pt(0)
    bp2.paragraph_format.space_after = Pt(2)
    r_tag = bp2.add_run(BRAND_TAGLINE)
    _set_run_font(r_tag, size_pt=10.5, italic=True, color=RGB_ACCENT)

    # Title Section
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(18)
    sp.paragraph_format.space_after = Pt(4)
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt_en = sp.add_run(req.report_title or BRAND_PRODUCT_EN)
    _set_run_font(rt_en, size_pt=21, bold=True, color=RGB_PRIMARY)

    sp_hi = doc.add_paragraph()
    sp_hi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp_hi.paragraph_format.space_before = Pt(0)
    sp_hi.paragraph_format.space_after = Pt(10)
    rt_hi = sp_hi.add_run(req.report_title_hi or BRAND_PRODUCT_HI)
    _set_run_font(rt_hi, size_pt=16, bold=True, color=RGB_PRIMARY_DARK)

    sp_desc = doc.add_paragraph()
    sp_desc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp_desc.paragraph_format.space_before = Pt(0)
    sp_desc.paragraph_format.space_after = Pt(10)
    sp_desc.paragraph_format.left_indent = Inches(0.35)
    sp_desc.paragraph_format.right_indent = Inches(0.35)
    rt_desc = sp_desc.add_run(BRAND_DESCRIPTION)
    _set_run_font(rt_desc, size_pt=10.5, italic=True, color=RGB_MUTED)

    # Fixed 30+3 Scope Strip
    scope_tbl = doc.add_table(rows=1, cols=1)
    scope_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sc_cell = scope_tbl.cell(0, 0)
    _set_cell_shading(sc_cell, HEX_PRIMARY)
    _set_cell_margins(sc_cell, top=90, bottom=90, left=160, right=160)
    sc_p = sc_cell.paragraphs[0]
    sc_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sc_r = sc_p.add_run(BRAND_SCOPE_LINE)
    _set_run_font(sc_r, size_pt=10.0, bold=True, color=RGB_WHITE)

    sp_gap = doc.add_paragraph()
    sp_gap.paragraph_format.space_before = Pt(14)
    sp_gap.paragraph_format.space_after = Pt(4)

    # Client & Chart Details Card
    gen_date = req.report_generation_date or datetime.now().strftime("%d.%m.%Y")
    dob_tob = " • ".join([v for v in [req.dob or "", req.tob or ""] if v.strip()]) or "—"
    meta_rows = [
        ("जातक का नाम / Client Name", req.client_name),
        ("जन्म तिथि व समय / Birth Date & Time", dob_tob),
        ("जन्म स्थान / Birth Place", req.place or "—"),
        ("रिपोर्ट तिथि / Report Date", gen_date),
        ("संदर्भ संख्या / Reference ID", req.ticket_id or "—"),
    ]
    if req.lagna:
        meta_rows.append(("लग्न / Ascendant", req.lagna))
    if req.moon_sign or req.moon_nakshatra:
        moon_val = " • ".join([v for v in [req.moon_sign or "", req.moon_nakshatra or ""] if v.strip()])
        meta_rows.append(("चंद्र राशि व नक्षत्र / Moon & Nakshatra", moon_val))
    if req.current_dasha:
        meta_rows.append(("वर्तमान दशा / Current Dasha", req.current_dasha))

    meta_tbl = doc.add_table(rows=len(meta_rows), cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(meta_tbl, HEX_BORDER, sz="4")
    for idx, (label, val) in enumerate(meta_rows):
        row = meta_tbl.rows[idx]
        _prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(2.5)
        c1.width = Inches(4.2)
        _set_cell_shading(c0, HEX_SURFACE)
        _set_cell_shading(c1, HEX_SURFACE_SOFT if idx % 2 == 0 else "FFFFFF")
        _set_cell_margins(c0, top=95, bottom=95, left=140, right=120)
        _set_cell_margins(c1, top=95, bottom=95, left=140, right=120)

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(1)
        p0.paragraph_format.space_after = Pt(1)
        r0 = p0.add_run(label)
        _set_run_font(r0, size_pt=10.0, bold=True, color=RGB_PRIMARY_DARK)

        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_before = Pt(1)
        p1.paragraph_format.space_after = Pt(1)
        r1 = p1.add_run(val)
        _set_run_font(r1, size_pt=10.5, bold=(idx == 0), color=RGB_TEXT)

    # Bottom Verification Assurance Box on Cover Page
    sp_bot = doc.add_paragraph()
    sp_bot.paragraph_format.space_before = Pt(22)
    sp_bot.paragraph_format.space_after = Pt(6)

    _add_callout_box(
        doc,
        [
            f"**गुणवत्ता एवं समीक्षा प्रमाणन:** {BRAND_REVIEW_LINE}",
            "**एडिटेबल ड्राफ्ट नोट:** यह Microsoft Word (.docx) ड्राफ्ट समीक्षा हेतु तैयार किया गया है। अंतिम स्वीकृति के उपरांत इसे लॉक्ड PDF के रूप में प्रेषित किया जाएगा।",
            "kundlisahihai.com  •  अहमदाबाद, भारत",
        ],
        border_hex=HEX_PRIMARY,
        fill_hex=HEX_SURFACE_SOFT,
    )

    doc.add_page_break()

    # ------------------------------------------------------------------
    # BODY CONTENT (MARKDOWN -> BRANDED EDITABLE DOCX)
    # ------------------------------------------------------------------
    lines = req.full_report_draft.replace("\r\n", "\n").split("\n")
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # Blank line
        if not stripped:
            i += 1
            continue

        # Horizontal rule
        if re.match(r"^[-*_]{3,}$", stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(8)
            _set_paragraph_bottom_border(p, color=HEX_BORDER, sz="6")
            i += 1
            continue

        # Markdown Table block
        if stripped.startswith("|") and "|" in stripped[1:]:
            tbl_lines: List[str] = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i])
                i += 1
            _add_markdown_table(doc, tbl_lines)
            continue

        # Blockquote / Callout block
        if stripped.startswith(">"):
            quote_lines: List[str] = []
            while i < n and lines[i].strip().startswith(">"):
                quote_lines.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            _add_callout_box(doc, quote_lines)
            continue

        # Headings (#, ##, ###, ####)
        h_match = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if h_match:
            level = len(h_match.group(1))
            title_text = h_match.group(2).strip()
            p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = True
            if level == 1:
                p.paragraph_format.space_before = Pt(14)
                p.paragraph_format.space_after = Pt(6)
                _set_paragraph_bottom_border(p, color=HEX_ACCENT, sz="10")
                _add_formatted_runs(p, title_text, base_size=16.0, base_color=RGB_PRIMARY, base_bold=True)
            elif level == 2:
                p.paragraph_format.space_before = Pt(13)
                p.paragraph_format.space_after = Pt(5)
                _set_paragraph_bottom_border(p, color=HEX_ACCENT, sz="6")
                _add_formatted_runs(p, title_text, base_size=14.0, base_color=RGB_PRIMARY, base_bold=True)
            elif level == 3:
                p.paragraph_format.space_before = Pt(10)
                p.paragraph_format.space_after = Pt(4)
                _add_formatted_runs(p, title_text, base_size=12.0, base_color=RGB_PRIMARY_DARK, base_bold=True)
            else:
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(3)
                _add_formatted_runs(p, title_text, base_size=11.0, base_color=RGB_ACCENT, base_bold=True)
            i += 1
            continue

        # Unordered bullet list
        b_match = re.match(r"^[-*•]\s+(.+)$", stripped)
        if b_match:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.28)
            p.paragraph_format.first_line_indent = Inches(-0.16)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.28
            rb = p.add_run("•  ")
            _set_run_font(rb, size_pt=11.0, bold=True, color=RGB_ACCENT)
            _add_formatted_runs(p, b_match.group(1).strip(), base_size=11.0, base_color=RGB_TEXT)
            i += 1
            continue

        # Numbered list
        num_match = re.match(r"^(\d+[.)])\s+(.+)$", stripped)
        if num_match:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.32)
            p.paragraph_format.first_line_indent = Inches(-0.22)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.28
            rn = p.add_run(f"{num_match.group(1)} ")
            _set_run_font(rn, size_pt=11.0, bold=True, color=RGB_PRIMARY)
            _add_formatted_runs(p, num_match.group(2).strip(), base_size=11.0, base_color=RGB_TEXT)
            i += 1
            continue

        # Standard paragraph
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.32
        _add_formatted_runs(p, stripped, base_size=11.0, base_color=RGB_TEXT)
        i += 1

    # ------------------------------------------------------------------
    # OPTIONAL INTERNAL ADMIN AUDIT PAGE (OFF BY DEFAULT)
    # ------------------------------------------------------------------
    if req.include_audit_page and req.audit_note_for_admin:
        doc.add_page_break()
        ap = doc.add_paragraph()
        ap.paragraph_format.space_before = Pt(6)
        ap.paragraph_format.space_after = Pt(8)
        _set_paragraph_bottom_border(ap, color=HEX_PRIMARY, sz="8")
        ar = ap.add_run("आंतरिक गुणवत्ता जाँच नोट (केवल एडमिन समीक्षा हेतु — PDF बनाने से पहले हटा दें)")
        _set_run_font(ar, size_pt=13.0, bold=True, color=RGB_PRIMARY)

        audit_lines = [ln.strip() for ln in req.audit_note_for_admin.replace("\r\n", "\n").split("\n") if ln.strip()]
        _add_callout_box(doc, audit_lines, border_hex=HEX_PRIMARY, fill_hex=HEX_SURFACE)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


@app.post("/api/generate-report-docx", dependencies=[Depends(verify_api_key), Depends(rate_limit_full)])
def generate_report_docx_json(req: ReportDocxRequest) -> Dict[str, Any]:
    """
    Generates a branded editable Word (.docx) draft for Anjushree Birla's review in Google Drive.
    Returns base64-encoded .docx + filename for n8n workflows.
    """
    docx_bytes = build_branded_report_docx(req)
    prefix = f"{_safe_filename(req.ticket_id)}_" if req.ticket_id else ""
    docx_filename = f"{prefix}{_safe_filename(req.client_name)}_Sampurna_Vedic_Life_Report_Draft.docx"

    return {
        "status": "ok",
        "docx_filename": docx_filename,
        "docx_mime_type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "docx_size_bytes": len(docx_bytes),
        "docx_base64": base64.b64encode(docx_bytes).decode("ascii"),
    }


@app.post("/api/generate-report-docx/binary", dependencies=[Depends(verify_api_key), Depends(rate_limit_full)])
def generate_report_docx_binary(req: ReportDocxRequest):
    """Returns the branded editable Word (.docx) report draft directly as a binary download."""
    docx_bytes = build_branded_report_docx(req)
    prefix = f"{_safe_filename(req.ticket_id)}_" if req.ticket_id else ""
    docx_filename = f"{prefix}{_safe_filename(req.client_name)}_Sampurna_Vedic_Life_Report_Draft.docx"

    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{docx_filename}"'},
    )
