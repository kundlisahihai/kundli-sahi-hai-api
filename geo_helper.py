"""
Kundli Sahi Hai — Flexible Date/Time Parser & City Geocoding Helper
Instant offline lookup for major Indian cities + OpenStreetMap Nominatim fallback.
"""
from __future__ import annotations

import re
from datetime import datetime
from typing import Optional, Tuple

import httpx

# Instant offline lookup (lat, lon, tz_offset) for major Indian & NRI cities
INDIAN_CITIES: dict[str, Tuple[float, float, float]] = {
    "ahmedabad": (23.0225, 72.5714, 5.5),
    "thaltej": (23.0497, 72.5117, 5.5),
    "gandhinagar": (23.2156, 72.6369, 5.5),
    "surat": (21.1702, 72.8311, 5.5),
    "vadodara": (22.3072, 73.1812, 5.5),
    "baroda": (22.3072, 73.1812, 5.5),
    "rajkot": (22.3039, 70.8022, 5.5),
    "bhavnagar": (21.7645, 72.1519, 5.5),
    "jamnagar": (22.4707, 70.0577, 5.5),
    "junagadh": (21.5222, 70.4579, 5.5),
    "anand": (22.5645, 72.9289, 5.5),
    "vapi": (20.3893, 72.9106, 5.5),
    "bharuch": (21.7051, 72.9959, 5.5),
    "mehsana": (23.5880, 72.3693, 5.5),
    "bhuj": (23.2420, 69.6669, 5.5),
    "sikar": (27.6094, 75.1398, 5.5),
    "jaipur": (26.9124, 75.7873, 5.5),
    "jodhpur": (26.2389, 73.0243, 5.5),
    "udaipur": (24.5854, 73.7125, 5.5),
    "kota": (25.2138, 75.8648, 5.5),
    "ajmer": (26.4499, 74.6399, 5.5),
    "bikaner": (28.0229, 73.3119, 5.5),
    "alwar": (27.5530, 76.6346, 5.5),
    "bhilwara": (25.3407, 74.6313, 5.5),
    "nagaur": (27.2020, 73.7336, 5.5),
    "kuchaman": (27.1477, 74.8559, 5.5),
    "kuchaman city": (27.1477, 74.8559, 5.5),
    "jhunjhunu": (28.1289, 75.3995, 5.5),
    "churu": (28.2920, 74.9642, 5.5),
    "pali": (25.7711, 73.3234, 5.5),
    "mumbai": (19.0760, 72.8777, 5.5),
    "bombay": (19.0760, 72.8777, 5.5),
    "navi mumbai": (19.0330, 73.0297, 5.5),
    "thane": (19.2183, 72.9781, 5.5),
    "pune": (18.5204, 73.8567, 5.5),
    "nagpur": (21.1458, 79.0882, 5.5),
    "nashik": (19.9975, 73.7898, 5.5),
    "aurangabad": (19.8762, 75.3433, 5.5),
    "kolhapur": (16.7050, 74.2433, 5.5),
    "solapur": (17.6599, 75.9064, 5.5),
    "delhi": (28.6139, 77.2090, 5.5),
    "new delhi": (28.6139, 77.2090, 5.5),
    "noida": (28.5355, 77.3910, 5.5),
    "gurugram": (28.4595, 77.0266, 5.5),
    "gurgaon": (28.4595, 77.0266, 5.5),
    "faridabad": (28.4089, 77.3178, 5.5),
    "ghaziabad": (28.6692, 77.4538, 5.5),
    "bengaluru": (12.9716, 77.5946, 5.5),
    "bangalore": (12.9716, 77.5946, 5.5),
    "mysuru": (12.2958, 76.6394, 5.5),
    "mysore": (12.2958, 76.6394, 5.5),
    "mangalore": (12.9141, 74.8560, 5.5),
    "hyderabad": (17.3850, 78.4867, 5.5),
    "secunderabad": (17.4399, 78.4983, 5.5),
    "visakhapatnam": (17.6868, 83.2185, 5.5),
    "vijayawada": (16.5062, 80.6480, 5.5),
    "chennai": (13.0827, 80.2707, 5.5),
    "madras": (13.0827, 80.2707, 5.5),
    "coimbatore": (11.0168, 76.9558, 5.5),
    "madurai": (9.9252, 78.1198, 5.5),
    "kochi": (9.9312, 76.2673, 5.5),
    "cochin": (9.9312, 76.2673, 5.5),
    "thiruvananthapuram": (8.5241, 76.9366, 5.5),
    "kolkata": (22.5726, 88.3639, 5.5),
    "calcutta": (22.5726, 88.3639, 5.5),
    "howrah": (22.5958, 88.2636, 5.5),
    "siliguri": (26.7271, 88.3953, 5.5),
    "indore": (22.7196, 75.8577, 5.5),
    "bhopal": (23.2599, 77.4126, 5.5),
    "gwalior": (26.2183, 78.1828, 5.5),
    "jabalpur": (23.1815, 79.9864, 5.5),
    "ujjain": (23.1765, 75.7885, 5.5),
    "raipur": (21.2514, 81.6296, 5.5),
    "bilaspur": (22.0797, 82.1391, 5.5),
    "lucknow": (26.8467, 80.9462, 5.5),
    "kanpur": (26.4499, 80.3319, 5.5),
    "varanasi": (25.3176, 82.9739, 5.5),
    "banaras": (25.3176, 82.9739, 5.5),
    "prayagraj": (25.4358, 81.8463, 5.5),
    "allahabad": (25.4358, 81.8463, 5.5),
    "agra": (27.1767, 78.0081, 5.5),
    "mathura": (27.4924, 77.6737, 5.5),
    "meerut": (28.9845, 77.7064, 5.5),
    "bareilly": (28.3670, 79.4304, 5.5),
    "gorakhpur": (26.7606, 83.3732, 5.5),
    "ayodhya": (26.7922, 82.1998, 5.5),
    "dehradun": (30.3165, 78.0322, 5.5),
    "haridwar": (29.9457, 78.1642, 5.5),
    "rishikesh": (30.0869, 78.2676, 5.5),
    "chandigarh": (30.7333, 76.7794, 5.5),
    "ludhiana": (30.9010, 75.8573, 5.5),
    "amritsar": (31.6340, 74.8723, 5.5),
    "jalandhar": (31.3260, 75.5762, 5.5),
    "patiala": (30.3398, 76.3869, 5.5),
    "shimla": (31.1048, 77.1734, 5.5),
    "jammu": (32.7266, 74.8570, 5.5),
    "srinagar": (34.0837, 74.7973, 5.5),
    "patna": (25.5941, 85.1376, 5.5),
    "gaya": (24.7914, 85.0002, 5.5),
    "ranchi": (23.3441, 85.3096, 5.5),
    "jamshedpur": (22.8046, 86.2029, 5.5),
    "bhubaneswar": (20.2961, 85.8245, 5.5),
    "cuttack": (20.4625, 85.8830, 5.5),
    "puri": (19.8135, 85.8312, 5.5),
    "guwahati": (26.1445, 91.7362, 5.5),
    "panaji": (15.4909, 73.8278, 5.5),
    "goa": (15.2993, 74.1240, 5.5),
    # Common NRI cities
    "dubai": (25.2048, 55.2708, 4.0),
    "abu dhabi": (24.4539, 54.3773, 4.0),
    "singapore": (1.3521, 103.8198, 8.0),
    "london": (51.5074, -0.1278, 0.0),
    "new york": (40.7128, -74.0060, -5.0),
    "toronto": (43.6532, -79.3832, -5.0),
    "sydney": (-33.8688, 151.2093, 10.0),
    "melbourne": (-37.8136, 144.9631, 10.0),
}


def parse_birth_datetime(dob: str, tob: str) -> datetime:
    """
    Flexibly parses DOB and TOB in common formats:
      DOB: '1980-02-14', '14/02/1980', '14-02-1980', '14 Feb 1980', 'Feb 14, 1980'
      TOB: '14:09:30', '14:09', '02:09:30 PM', '02:09 PM', '2:09pm'
    """
    dob_clean = dob.strip()
    dob_formats = [
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d %b %Y",
        "%d %B %Y",
        "%b %d, %Y",
        "%B %d, %Y",
        "%d.%m.%Y",
    ]
    parsed_date = None
    for fmt in dob_formats:
        try:
            parsed_date = datetime.strptime(dob_clean, fmt).date()
            break
        except ValueError:
            continue
    if parsed_date is None:
        raise ValueError(f"Unsupported date format: '{dob}'. Use YYYY-MM-DD or DD/MM/YYYY.")

    tob_clean = re.sub(r"\s+", " ", tob.strip().upper())
    tob_clean = re.sub(r"(\d)(AM|PM)$", r"\1 \2", tob_clean)
    tob_formats = [
        "%H:%M:%S",
        "%H:%M",
        "%I:%M:%S %p",
        "%I:%M %p",
        "%I %p",
    ]
    parsed_time = None
    for fmt in tob_formats:
        try:
            parsed_time = datetime.strptime(tob_clean, fmt).time()
            break
        except ValueError:
            continue
    if parsed_time is None:
        raise ValueError(f"Unsupported time format: '{tob}'. Use HH:MM, HH:MM:SS, or HH:MM AM/PM.")

    return datetime.combine(parsed_date, parsed_time)


def resolve_place(
    place: str,
    lat: Optional[float] = None,
    lon: Optional[float] = None,
    tz_offset: Optional[float] = None,
) -> Tuple[float, float, float, str]:
    """
    Returns (lat, lon, tz_offset, resolved_place_name).
    Uses explicit coordinates if provided, else instant offline table, else OpenStreetMap Nominatim.
    """
    if lat is not None and lon is not None:
        tz = tz_offset if tz_offset is not None else 5.5
        return float(lat), float(lon), float(tz), place.strip()

    cleaned = place.strip()
    primary_token = cleaned.split(",")[0].strip().lower()
    if primary_token in INDIAN_CITIES:
        c_lat, c_lon, c_tz = INDIAN_CITIES[primary_token]
        return c_lat, c_lon, (tz_offset if tz_offset is not None else c_tz), cleaned

    # Fallback: OpenStreetMap Nominatim geocoding
    try:
        with httpx.Client(timeout=8.0) as client:
            resp = client.get(
                "https://nominatim.openstreetmap.org/search",
                params={"q": cleaned, "format": "json", "limit": 1},
                headers={"User-Agent": "KundliSahiHai-JyotishAPI/1.0 (kundlisahihai@gmail.com)"},
            )
            resp.raise_for_status()
            results = resp.json()
            if results:
                r_lat = float(results[0]["lat"])
                r_lon = float(results[0]["lon"])
                display = results[0].get("display_name", cleaned)
                if tz_offset is not None:
                    r_tz = float(tz_offset)
                elif 6.0 <= r_lat <= 37.5 and 68.0 <= r_lon <= 97.5:
                    r_tz = 5.5  # India IST
                else:
                    r_tz = round(r_lon / 15.0 * 2) / 2.0
                return r_lat, r_lon, r_tz, display
    except Exception:
        pass

    raise ValueError(
        f"Could not resolve coordinates for place '{place}'. Please pass 'lat' and 'lon' explicitly or use 'City, State'."
    )
