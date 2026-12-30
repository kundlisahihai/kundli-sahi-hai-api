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
from datetime import datetime
from typing import Any, Dict, List, Optional

import swisseph as swe
from fastapi import Depends, FastAPI, Header, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel, Field

from geo_helper import parse_birth_datetime, resolve_place
from jyotish_engine import (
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

API_KEY = os.getenv("API_KEY", "").strip()
REQUIRE_KEY_ON_PREVIEW = os.getenv("REQUIRE_KEY_ON_PREVIEW", "false").lower() == "true"
ALLOWED_ORIGINS_RAW = os.getenv(
    "ALLOWED_ORIGINS",
    "https://kundlisahihai.com,https://www.kundlisahihai.com,https://kundlisahihai.in,http://localhost:3000,http://localhost:5173",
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


@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "service": "Kundli Sahi Hai Vedic Jyotish API",
        "ayanamsa": "Sidereal Lahiri (Swiss Ephemeris)",
        "endpoints": ["/api/preview", "/api/full-kundali", "/api/full-kundali/excel"],
    }


@app.post("/api/preview", dependencies=[Depends(verify_preview_key)])
def kundali_preview(req: KundaliRequest) -> Dict[str, Any]:
    """
    Fast (<0.3s) front-end Kundali & Dasha preview for kundlisahihai.com.
    Computes D1 Lagna, D9 Navamsa, Planetary Table, Panchang, Chalit Shifts,
    Current Mahadasha/Antardasha/Pratyantardasha, and Mahadasha Timeline.
    """
    try:
        birth_dt = parse_birth_datetime(req.dob, req.tob)
        lat, lon, tz_offset, resolved_place = resolve_place(req.place, req.lat, req.lon, req.tz_offset)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    ut_h = birth_dt.hour + birth_dt.minute / 60.0 + birth_dt.second / 3600.0 - tz_offset
    jd = swe.julday(birth_dt.year, birth_dt.month, birth_dt.day, ut_h)
    pos, _, ascmc = calc_positions(jd, lat, lon)
    chalit, _ = calc_bhava_chalit(pos, ascmc)
    states = calc_planetary_states(pos)
    panchang = calc_panchang(jd, tz_offset, pos)
    timeline = calc_vimshottari_timeline(birth_dt, pos["Moon"]["lon"])

    now = datetime.now()
    cur_md, cur_ad, cur_pd = get_dasha_at(timeline, now)

    # Extract Mahadasha summary blocks (unique MD spans)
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

    # Extract Antardashas for the currently running Mahadasha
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
    d9_lagna_sign, _ = varga_longitude(pos["Lagna"]["lon"], 9)

    # House-wise D1 & D9 map (1..12) for easy North/South Indian chart rendering on website
    d1_houses: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    d9_houses: Dict[int, List[str]] = {h: [] for h in range(1, 13)}
    planets_table: List[Dict[str, Any]] = []

    for p in PLANETS_ORDER:
        info = pos[p]
        s_idx = info["sign"]
        h_num = info["house"]
        d1_houses[h_num].append(p)
        d9_s, d9_lon = varga_longitude(info["lon"], 9)
        d9_h = ((d9_s - d9_lagna_sign) % 12) + 1
        d9_houses[d9_h].append(p)
        fn_cat, fn_note = functional_nature(lagna_sign, p)
        planets_table.append({
            "planet": p,
            "planet_hi": PLANET_HI.get(p, p),
            "sign": SIGNS[s_idx],
            "sign_hi": SIGNS_HI[s_idx],
            "sign_num": s_idx + 1,
            "degree": _format_deg(info["deg"]),
            "house": h_num,
            "chalit_house": chalit[p]["chalit_house"],
            "chalit_shifted": chalit[p]["shifted"],
            "nakshatra": info["nak"]["name"],
            "pada": info["nak"]["pada"],
            "nakshatra_lord": info["nak"]["lord"],
            "dignity": get_dignity(p, s_idx),
            "retrograde": bool(info["retro"]),
            "state": states[p]["summary"],
            "functional_nature": fn_cat,
            "d9_sign": SIGNS[d9_s],
            "d9_sign_hi": SIGNS_HI[d9_s],
            "d9_house": d9_h,
        })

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
            "moon_sign": {"sign": SIGNS[pos["Moon"]["sign"]], "sign_hi": SIGNS_HI[pos["Moon"]["sign"]], "sign_num": pos["Moon"]["sign"] + 1},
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
        "charts": {
            "d1_lagna_sign_num": lagna_sign + 1,
            "d1_houses": d1_houses,
            "d9_lagna_sign_num": d9_lagna_sign + 1,
            "d9_houses": d9_houses,
        },
        "planets": planets_table,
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


@app.post("/api/full-kundali", dependencies=[Depends(verify_api_key)])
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


@app.post("/api/full-kundali/excel", dependencies=[Depends(verify_api_key)])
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
