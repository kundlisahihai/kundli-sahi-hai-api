"""
Kundli Sahi Hai — Unified Vedic Jyotish Cloud API (FastAPI)
Single Source of Astronomical Truth (pyswisseph, Sidereal Lahiri) for:
  1. Website + PWA (kundlisahihai.com)  -> POST /api/preview (fast, ₹0 AI cost)
  2. n8n Workflow A (WhatsApp & Paid)   -> POST /api/full-kundali (5-tab Hindi Excel + AI JSON)
  3. Direct Excel Download              -> POST /api/full-kundali/excel
"""
from __future__ import annotations

import base64
import os
import re
import tempfile
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional

import swisseph as swe
from collections import defaultdict
import time as _time
from fastapi import Depends, FastAPI, Header, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel, Field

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
from commerce_routes import commerce_router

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

API_KEY = os.getenv("API_KEY", "").strip()
REQUIRE_KEY_ON_PREVIEW = os.getenv("REQUIRE_KEY_ON_PREVIEW", "false").lower() == "true"
ALLOWED_ORIGINS_RAW = os.getenv(
    "ALLOWED_ORIGINS",
    "https://kundlisahihai.com,https://www.kundlisahihai.com,https://kundlisahihai.in,https://kundlisahihai-website.onrender.com,http://localhost:3000,http://localhost:5173",
)
ALLOWED_ORIGINS = [o.strip() for o in ALLOWED_ORIGINS_RAW.split(",") if o.strip()]

app = FastAPI(
    title="Kundli Sahi Hai — Vedic Jyotish API",
    description="Single-source Swiss Ephemeris (Sidereal Lahiri) engine powering Website preview, n8n multi-AI drafts, and 5-tab Hindi Excel workbooks.",
    version="1.0.0",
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
        "ayanamsa": "Sidereal Lahiri (Swiss Ephemeris)",
        "endpoints": ["/api/preview", "/api/full-kundali", "/api/full-kundali/excel", "/api/catalog", "/api/pricing/quote", "/api/orders/create", "/api/orders/verify-payment"],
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
    # Add Muntha marker directly into its Varsha house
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
    """Compact, high-signal structured JSON for Gemini (16 books), Claude & ChatGPT."""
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
        fn_cat, fn_note = functional_nature(lagna_sign, p)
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

    # Next 36 months summary (quarterly snapshots + major changes)
    planner_3yr = [
        {
            "month": row["month_dt"].strftime("%Y-%m"),
            "dasha": f"{row['md']['planet']}-{row['ad']['planet']}-{row['pd']['planet']}",
            "changes": row["changes"],
            "avg_score": row["avg_score"],
            "verdict": row["verdict"],
            "sade_sati": row["sade_sati_str"],
            "double_transit": row["double_transit_str"],
        }
        for row in data["planner"][:36]
    ]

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
        "upcoming_3yr_planner": planner_3yr,
    }


@app.post("/api/full-kundali", dependencies=[Depends(verify_api_key), Depends(rate_limit_full)])
def full_kundali(req: KundaliRequest) -> Dict[str, Any]:
    """
    Post-payment endpoint for n8n Workflow A.
    Returns:
      - ai_brief_json: Compact structured Vedic Jyotish JSON for Gemini (16 books), Claude & ChatGPT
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
