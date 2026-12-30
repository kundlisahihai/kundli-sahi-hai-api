"""
Vedic Jyotish Calculation Engine (Swiss Ephemeris - Sidereal Lahiri)
Computes D1-D60 Shodashavarga, Ashtakavarga (BAV/SAV), Shadbala, Bhava Bala,
Panchadha Maitri, Functional Nature, Vimshottari Dasha (MD/AD/PD), 10-Year Transits,
Planetary States (Combustion/Asta, Baladi Avastha, Graha Yuddha, Gandanta, Pushkara),
Sripati Bhava Chalit, Birth Panchang, Auto Yogas & Doshas (with Cancellations),
Jaimini Chara Karakas & Karakamsa, Sade Sati / Dhaiya, Double Transit, and Yogini Dasha.
"""
import math
from datetime import datetime, timedelta
import swisseph as swe

swe.set_sid_mode(swe.SIDM_LAHIRI)

SIGNS = [
    "Aries", "Taurus", "Gemini", "Cancer", "Leo", "Virgo",
    "Libra", "Scorpio", "Sagittarius", "Capricorn", "Aquarius", "Pisces"
]
SIGN_ELEMENTS = [
    "Fire (Agni)", "Earth (Prithvi)", "Air (Vayu)", "Water (Jala)",
    "Fire (Agni)", "Earth (Prithvi)", "Air (Vayu)", "Water (Jala)",
    "Fire (Agni)", "Earth (Prithvi)", "Air (Vayu)", "Water (Jala)"
]
SIGN_LORDS = [
    "Mars", "Venus", "Mercury", "Moon", "Sun", "Mercury",
    "Venus", "Mars", "Jupiter", "Saturn", "Saturn", "Jupiter"
]
HOUSE_NAMES = [
    "1st (Tanu)", "2nd (Dhana)", "3rd (Sahaja)", "4th (Sukha)",
    "5th (Putra)", "6th (Ari)", "7th (Yuvati)", "8th (Randhra)",
    "9th (Dharma)", "10th (Karma)", "11th (Labha)", "12th (Vyaya)"
]
HOUSE_THEMES_SHORT = [
    "self, body, personality", "wealth, family, speech", "courage, siblings, skills",
    "home, mother, property, peace", "children, intellect, romance", "enemies, debts, disease, service",
    "marriage, partners, business", "longevity, transformation, inheritance", "fortune, dharma, father, guru",
    "career, status, authority", "gains, network, fulfilment", "expenses, foreign, sleep, moksha"
]
HOUSE_BODY_PARTS = [
    "Head, brain, face, nervous system",
    "Right eye, face, mouth, teeth, throat, voice",
    "Arms, shoulders, hands, collarbone, right ear",
    "Chest, heart, lungs, diaphragm",
    "Stomach, upper abdomen, spine, liver",
    "Intestines, digestive tract, lower abdomen, kidneys",
    "Lower back, pelvis, kidneys, reproductive organs",
    "Pelvis, excretory system, chronic stress/immunity",
    "Thighs, hips, arterial system, sciatic nerve",
    "Knees, joints, bones, skeletal structure",
    "Calves, ankles, shins, left ear, circulation",
    "Feet, toes, left eye, lymphatic system, sleep"
]
HOUSE_RELATIONSHIPS = [
    "Self, paternal grandfather, maternal grandmother",
    "Immediate family, lineage, spouse's family",
    "Younger siblings, peers, neighbors, cousins",
    "Mother, maternal aunts/uncles, domestic circle",
    "Children, romantic partners, students/disciples",
    "Maternal uncle, coworkers, subordinates, rivals",
    "Spouse, life partner, business partners, clients",
    "In-laws, spouse's family resources",
    "Father, gurus, mentors, teachers, grandchildren",
    "Bosses, authorities, government, mother-in-law",
    "Elder siblings, friends, social circles, benefactors",
    "Secret enemies, strangers, foreign contacts"
]

PLANET_KARAKATVA = {
    "Sun": "soul, authority, father, govt",
    "Moon": "mind, mother, emotions, public",
    "Mars": "energy, courage, property, siblings",
    "Mercury": "intellect, business, communication",
    "Jupiter": "wisdom, wealth, children, guru",
    "Venus": "love, marriage, luxury, arts",
    "Saturn": "discipline, karma, delay, service",
    "Rahu": "ambition, foreign, technology, sudden gains",
    "Ketu": "detachment, moksha, past karma, losses"
}

NAKSHATRAS = [
    ("Ashwini", "Ketu", "Deva", "Adi (Vata)", "Ashwa", "Vaishya", "speed, healing, new beginnings"),
    ("Bharani", "Venus", "Manushya", "Madhya (Pitta)", "Gaja", "Mleccha", "restraint, transformation, bearing burden"),
    ("Krittika", "Sun", "Rakshasa", "Antya (Kapha)", "Mesha", "Brahmin", "cutting, purification, sharp speech"),
    ("Rohini", "Moon", "Manushya", "Antya (Kapha)", "Sarpa", "Shudra", "growth, beauty, comfort"),
    ("Mrigashira", "Mars", "Deva", "Madhya (Pitta)", "Sarpa", "Servant", "seeking, curiosity, travel"),
    ("Ardra", "Rahu", "Manushya", "Adi (Vata)", "Shwana", "Butcher", "storms, upheaval, intellect"),
    ("Punarvasu", "Jupiter", "Deva", "Adi (Vata)", "Marjara", "Vaishya", "renewal, return, safe homecoming"),
    ("Pushya", "Saturn", "Deva", "Madhya (Pitta)", "Mesha", "Kshatriya", "nourishment, protection, guidance"),
    ("Ashlesha", "Mercury", "Rakshasa", "Antya (Kapha)", "Marjara", "Mleccha", "secrecy, hypnotic, kundalini"),
    ("Magha", "Ketu", "Rakshasa", "Antya (Kapha)", "Mushika", "Shudra", "ancestry, authority, throne"),
    ("Purva Phalguni", "Venus", "Manushya", "Madhya (Pitta)", "Mushika", "Brahmin", "pleasure, creativity, romance"),
    ("Uttara Phalguni", "Sun", "Manushya", "Adi (Vata)", "Gau", "Kshatriya", "patronage, friendship, contracts"),
    ("Hasta", "Moon", "Deva", "Adi (Vata)", "Mahisha", "Vaishya", "skill, craftsmanship, dexterity"),
    ("Chitra", "Mars", "Rakshasa", "Madhya (Pitta)", "Vyaghra", "Servant", "design, brilliance, artistry"),
    ("Swati", "Rahu", "Deva", "Antya (Kapha)", "Mahisha", "Butcher", "independence, trade, flexibility"),
    ("Vishakha", "Jupiter", "Rakshasa", "Antya (Kapha)", "Vyaghra", "Mleccha", "determination, goal focus, ambition"),
    ("Anuradha", "Saturn", "Deva", "Madhya (Pitta)", "Mriga", "Shudra", "devotion, friendship, organisation"),
    ("Jyeshtha", "Mercury", "Rakshasa", "Adi (Vata)", "Mriga", "Servant", "seniority, protection, power"),
    ("Mula", "Ketu", "Rakshasa", "Adi (Vata)", "Shwana", "Butcher", "roots, uprooting, research"),
    ("Purva Ashadha", "Venus", "Manushya", "Madhya (Pitta)", "Vanara", "Brahmin", "invincibility, purification, victory"),
    ("Uttara Ashadha", "Sun", "Manushya", "Antya (Kapha)", "Nakula", "Kshatriya", "lasting victory, ethics, leadership"),
    ("Shravana", "Moon", "Deva", "Antya (Kapha)", "Vanara", "Mleccha", "listening, learning, connection"),
    ("Dhanishta", "Mars", "Rakshasa", "Madhya (Pitta)", "Simha", "Servant", "wealth, rhythm, fame"),
    ("Shatabhisha", "Rahu", "Rakshasa", "Adi (Vata)", "Ashwa", "Butcher", "healing, secrecy, research"),
    ("Purva Bhadrapada", "Jupiter", "Manushya", "Adi (Vata)", "Simha", "Brahmin", "intensity, transformation, sacrifice"),
    ("Uttara Bhadrapada", "Saturn", "Manushya", "Madhya (Pitta)", "Gau", "Kshatriya", "depth, wisdom, restraint"),
    ("Revati", "Mercury", "Deva", "Antya (Kapha)", "Gaja", "Shudra", "nourishment, completion, safe journeys"),
]

NAT_REL = {
    "Sun":     {"Sun": 0, "Moon": 1, "Mars": 1, "Mercury": 0, "Jupiter": 1, "Venus": -1, "Saturn": -1, "Rahu": -1, "Ketu": -1},
    "Moon":    {"Sun": 1, "Moon": 0, "Mars": 0, "Mercury": 1, "Jupiter": 0, "Venus": 0, "Saturn": 0, "Rahu": -1, "Ketu": 0},
    "Mars":    {"Sun": 1, "Moon": 1, "Mars": 0, "Mercury": -1, "Jupiter": 1, "Venus": 0, "Saturn": 0, "Rahu": -1, "Ketu": 1},
    "Mercury": {"Sun": 1, "Moon": -1, "Mars": 0, "Mercury": 0, "Jupiter": 0, "Venus": 1, "Saturn": 0, "Rahu": 1, "Ketu": 0},
    "Jupiter": {"Sun": 1, "Moon": 1, "Mars": 1, "Mercury": -1, "Jupiter": 0, "Venus": -1, "Saturn": 0, "Rahu": -1, "Ketu": 0},
    "Venus":   {"Sun": -1, "Moon": -1, "Mars": 0, "Mercury": 1, "Jupiter": 0, "Venus": 0, "Saturn": 1, "Rahu": 1, "Ketu": 1},
    "Saturn":  {"Sun": -1, "Moon": -1, "Mars": -1, "Mercury": 1, "Jupiter": 0, "Venus": 1, "Saturn": 0, "Rahu": 1, "Ketu": 0},
    "Rahu":    {"Sun": -1, "Moon": -1, "Mars": -1, "Mercury": 1, "Jupiter": 0, "Venus": 1, "Saturn": 1, "Rahu": 0, "Ketu": 0},
    "Ketu":    {"Sun": -1, "Moon": 0, "Mars": 1, "Mercury": 0, "Jupiter": 0, "Venus": 1, "Saturn": 1, "Rahu": 0, "Ketu": 0},
}

EXALT_SIGN = {"Sun": 0, "Moon": 1, "Mars": 9, "Mercury": 5, "Jupiter": 3, "Venus": 11, "Saturn": 6}
DEBIL_SIGN = {"Sun": 6, "Moon": 7, "Mars": 3, "Mercury": 11, "Jupiter": 9, "Venus": 5, "Saturn": 0}
EXALT_DEG = {"Sun": 10.0, "Moon": 33.0, "Mars": 298.0, "Mercury": 165.0, "Jupiter": 95.0, "Venus": 357.0, "Saturn": 200.0}
OWN_SIGNS = {
    "Sun": [4], "Moon": [3], "Mars": [0, 7], "Mercury": [2, 5],
    "Jupiter": [8, 11], "Venus": [1, 6], "Saturn": [9, 10], "Rahu": [], "Ketu": []
}
MOOLTRIKONA = {"Sun": 4, "Moon": 1, "Mars": 0, "Mercury": 5, "Jupiter": 8, "Venus": 6, "Saturn": 10}

BAV_RULES = {
    "Sun": {
        "Sun": [1,2,4,7,8,9,10,11], "Moon": [3,6,10,11], "Mars": [1,2,4,7,8,9,10,11],
        "Mercury": [3,5,6,9,10,11,12], "Jupiter": [5,6,9,11], "Venus": [6,7,12],
        "Saturn": [1,2,4,7,8,9,10,11], "Lagna": [3,4,6,10,11,12]
    },
    "Moon": {
        "Sun": [3,6,7,8,10,11], "Moon": [1,3,6,7,10,11], "Mars": [2,3,5,6,9,10,11],
        "Mercury": [1,3,4,5,7,8,10,11], "Jupiter": [1,4,7,8,10,11,12], "Venus": [3,4,5,7,9,10,11],
        "Saturn": [3,5,6,11], "Lagna": [3,6,10,11]
    },
    "Mars": {
        "Sun": [3,5,6,10,11], "Moon": [3,6,11], "Mars": [1,2,4,7,8,10,11],
        "Mercury": [3,5,6,11], "Jupiter": [6,10,11,12], "Venus": [6,8,11,12],
        "Saturn": [1,4,7,8,9,10,11], "Lagna": [1,3,6,10,11]
    },
    "Mercury": {
        "Sun": [5,6,9,11,12], "Moon": [2,4,6,8,10,11], "Mars": [1,2,4,7,8,9,10,11],
        "Mercury": [1,3,5,6,9,10,11,12], "Jupiter": [6,8,11,12], "Venus": [1,2,3,4,5,8,9,11],
        "Saturn": [1,2,4,7,8,9,10,11], "Lagna": [1,2,4,6,8,10,11]
    },
    "Jupiter": {
        "Sun": [1,2,3,4,7,8,9,10,11], "Moon": [2,5,7,9,11], "Mars": [1,2,4,7,8,10,11],
        "Mercury": [1,2,4,5,6,9,10,11], "Jupiter": [1,2,3,4,7,8,10,11], "Venus": [2,5,6,9,10,11],
        "Saturn": [3,5,6,12], "Lagna": [1,2,4,5,6,7,9,10,11]
    },
    "Venus": {
        "Sun": [8,11,12], "Moon": [1,2,3,4,5,8,9,11,12], "Mars": [3,5,6,9,11,12],
        "Mercury": [3,5,6,9,11], "Jupiter": [5,8,9,10,11], "Venus": [1,2,3,4,5,8,9,10,11],
        "Saturn": [3,4,5,8,9,10,11], "Lagna": [1,2,3,4,5,8,9,11]
    },
    "Saturn": {
        "Sun": [1,2,4,7,8,10,11], "Moon": [3,6,11], "Mars": [3,5,6,10,11,12],
        "Mercury": [6,8,9,10,11,12], "Jupiter": [5,6,11,12], "Venus": [6,11,12],
        "Saturn": [3,5,6,11], "Lagna": [1,3,4,6,10,11]
    }
}

VIM_ORDER = ["Ketu", "Venus", "Sun", "Moon", "Mars", "Rahu", "Jupiter", "Saturn", "Mercury"]
VIM_YEARS = {"Ketu": 7, "Venus": 20, "Sun": 6, "Moon": 10, "Mars": 7, "Rahu": 18, "Jupiter": 16, "Saturn": 19, "Mercury": 17}

YOGINI_ORDER = [
    ("Mangala", "Moon", 1), ("Pingala", "Sun", 2), ("Dhanya", "Jupiter", 3),
    ("Bhramari", "Mars", 4), ("Bhadrika", "Mercury", 5), ("Ulka", "Saturn", 6),
    ("Siddha", "Venus", 7), ("Sankata", "Rahu", 8)
]

TITHI_NAMES = [
    "Pratipada", "Dwitiya", "Tritiya", "Chaturthi", "Panchami", "Shashthi", "Saptami",
    "Ashtami", "Navami", "Dashami", "Ekadashi", "Dwadashi", "Trayodashi", "Chaturdashi", "Purnima",
    "Pratipada", "Dwitiya", "Tritiya", "Chaturthi", "Panchami", "Shashthi", "Saptami",
    "Ashtami", "Navami", "Dashami", "Ekadashi", "Dwadashi", "Trayodashi", "Chaturdashi", "Amavasya"
]
TITHI_LORDS = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu"]
# Dagdha Rashis (Burnt Signs) by Tithi number 1..15 (Shukla/Krishna same; 15=None)
DAGDHA_RASHIS = {
    1: [6, 9], 2: [8, 11], 3: [9, 4], 4: [1, 10], 5: [2, 5],
    6: [0, 4], 7: [3, 8], 8: [2, 5], 9: [4, 7], 10: [4, 7],
    11: [8, 11], 12: [6, 9], 13: [1, 4], 14: [2, 5, 8, 11], 15: []
}
NITYA_YOGAS = [
    "Vishkumbha", "Priti", "Ayushman", "Saubhagya", "Shobhana", "Atiganda", "Sukarma", "Dhriti", "Shula",
    "Ganda", "Vriddhi", "Dhruva", "Vyaghata", "Harshana", "Vajra", "Siddhi", "Vyatipata", "Variyan",
    "Parigha", "Shiva", "Siddha", "Sadhya", "Shubha", "Shukla", "Brahma", "Indra", "Vaidhriti"
]
INAU_YOGAS = {"Vishkumbha", "Atiganda", "Shula", "Ganda", "Vyaghata", "Vajra", "Vyatipata", "Parigha", "Vaidhriti"}

PLANET_UPAY = {
    "Sun":     ("Wheat, jaggery, copper on Sunday", "Ruby", "Om Suryaya Namah / Aditya Hridayam"),
    "Moon":    ("Rice, milk, white cloth on Monday", "Pearl", "Om Chandraya Namah"),
    "Mars":    ("Masoor dal, red cloth on Tuesday", "Red Coral", "Om Mangalaya Namah / Hanuman Chalisa"),
    "Mercury": ("Green moong, green cloth on Wednesday", "Emerald", "Om Budhaya Namah"),
    "Jupiter": ("Chana dal, turmeric, yellow cloth on Thursday", "Yellow Sapphire", "Om Gurave Namah"),
    "Venus":   ("White sweets, rice, curd on Friday", "Diamond / White Sapphire", "Om Shukraya Namah"),
    "Saturn":  ("Black sesame, mustard oil, black cloth on Saturday", "Blue Sapphire", "Om Shanaye Namah"),
    "Rahu":    ("Black sesame, blue-black cloth on Saturday", "Hessonite (Gomed)", "Om Raam Rahave Namah / Durga mantra"),
    "Ketu":    ("Blanket, sesame, feed dogs on Tuesday/Saturday", "Cat's Eye", "Om Ketave Namah / Ganesh mantra"),
}

SHADBALA_MIN = {"Sun": 300.0, "Moon": 360.0, "Mars": 300.0, "Mercury": 420.0, "Jupiter": 390.0, "Venus": 330.0, "Saturn": 300.0}
NAISARGIKA_BALA = {"Sun": 60.0, "Moon": 51.43, "Venus": 42.85, "Jupiter": 34.28, "Mercury": 25.70, "Mars": 17.14, "Saturn": 8.57}

SWE_PLANETS = [
    ("Sun", swe.SUN), ("Moon", swe.MOON), ("Mars", swe.MARS),
    ("Mercury", swe.MERCURY), ("Jupiter", swe.JUPITER), ("Venus", swe.VENUS),
    ("Saturn", swe.SATURN), ("Rahu", swe.MEAN_NODE)
]

def get_nakshatra_info(lon):
    lon = lon % 360.0
    idx = int(lon / (360.0 / 27.0)) % 27
    rem = lon - idx * (360.0 / 27.0)
    pada = int(rem / (360.0 / 108.0)) + 1
    if pada > 4:
        pada = 4
    n = NAKSHATRAS[idx]
    return {
        "index": idx, "name": n[0], "lord": n[1], "pada": pada,
        "gana": n[2], "nadi": n[3], "yoni": n[4], "varna": n[5], "karakatva": n[6]
    }

def get_dignity(planet, sign_idx):
    if planet in ("Rahu", "Ketu"):
        lord = SIGN_LORDS[sign_idx]
        r = NAT_REL[planet][lord]
        return "Friend" if r == 1 else ("Enemy" if r == -1 else "Neutral")
    if EXALT_SIGN.get(planet) == sign_idx:
        return "Exalted"
    if DEBIL_SIGN.get(planet) == sign_idx:
        return "Debil."
    if sign_idx in OWN_SIGNS.get(planet, []):
        return "Own"
    lord = SIGN_LORDS[sign_idx]
    r = NAT_REL[planet][lord]
    return "Friend" if r == 1 else ("Enemy" if r == -1 else "Neutral")

def varga_longitude(lon, d):
    lon = lon % 360.0
    sign = int(lon // 30) % 12
    deg = lon % 30.0
    part_size = 30.0 / d
    part = int(deg // part_size)
    if part >= d:
        part = d - 1
    deg_in_part = (deg - part * part_size) * d

    if d == 1: vs = sign
    elif d == 2:
        vs = (4 if part == 0 else 3) if sign % 2 == 0 else (3 if part == 0 else 4)
    elif d == 3: vs = (sign + part * 4) % 12
    elif d == 4: vs = (sign + part * 3) % 12
    elif d == 7: vs = ((sign if sign % 2 == 0 else (sign + 6) % 12) + part) % 12
    elif d == 9: vs = ([0, 9, 6, 3][sign % 4] + part) % 12
    elif d == 10: vs = ((sign if sign % 2 == 0 else (sign + 8) % 12) + part) % 12
    elif d == 12: vs = (sign + part) % 12
    elif d == 16: vs = ([0, 4, 8][sign % 3] + part) % 12
    elif d == 20: vs = ([0, 8, 4][sign % 3] + part) % 12
    elif d == 24: vs = ((4 if sign % 2 == 0 else 3) + part) % 12
    elif d == 27: vs = ([0, 3, 6, 9][sign % 4] + part) % 12
    elif d == 30:
        if sign % 2 == 0:
            if deg < 5: vs, deg_in_part = 0, (deg / 5.0) * 30.0
            elif deg < 10: vs, deg_in_part = 10, ((deg - 5) / 5.0) * 30.0
            elif deg < 18: vs, deg_in_part = 8, ((deg - 10) / 8.0) * 30.0
            elif deg < 25: vs, deg_in_part = 2, ((deg - 18) / 7.0) * 30.0
            else: vs, deg_in_part = 6, ((deg - 25) / 5.0) * 30.0
        else:
            if deg < 5: vs, deg_in_part = 1, (deg / 5.0) * 30.0
            elif deg < 12: vs, deg_in_part = 5, ((deg - 5) / 7.0) * 30.0
            elif deg < 20: vs, deg_in_part = 11, ((deg - 12) / 8.0) * 30.0
            elif deg < 25: vs, deg_in_part = 9, ((deg - 20) / 5.0) * 30.0
            else: vs, deg_in_part = 7, ((deg - 25) / 5.0) * 30.0
    elif d == 40: vs = ((0 if sign % 2 == 0 else 6) + part) % 12
    elif d == 45: vs = ([0, 4, 8][sign % 3] + part) % 12
    elif d == 60: vs = (sign + part) % 12
    else: vs = sign
    return vs, vs * 30.0 + deg_in_part

def calc_positions(jd, lat, lon):
    cusps, ascmc = swe.houses_ex(jd, lat, lon, b'P', swe.FLG_SIDEREAL)
    asc = ascmc[0] % 360.0
    out = {
        "Lagna": {
            "lon": asc, "sign": int(asc // 30) % 12, "deg": asc % 30.0,
            "speed": 0.0, "retro": False, "nak": get_nakshatra_info(asc),
            "house": 1
        }
    }
    lagna_sign = out["Lagna"]["sign"]
    for name, pid in SWE_PLANETS:
        res, _ = swe.calc_ut(jd, pid, swe.FLG_SIDEREAL | swe.FLG_SPEED)
        plon = res[0] % 360.0
        psign = int(plon // 30) % 12
        retro = (res[3] < 0) and (name not in ("Sun", "Moon", "Rahu"))
        house = ((psign - lagna_sign) % 12) + 1
        out[name] = {
            "lon": plon, "sign": psign, "deg": plon % 30.0,
            "speed": res[3], "retro": retro, "nak": get_nakshatra_info(plon),
            "house": house, "dignity": get_dignity(name, psign)
        }
        if name == "Rahu":
            klon = (plon + 180.0) % 360.0
            ksign = int(klon // 30) % 12
            out["Ketu"] = {
                "lon": klon, "sign": ksign, "deg": klon % 30.0,
                "speed": res[3], "retro": False, "nak": get_nakshatra_info(klon),
                "house": ((ksign - lagna_sign) % 12) + 1, "dignity": get_dignity("Ketu", ksign)
            }
    return out, cusps, ascmc

def calc_bhava_chalit(pos, ascmc):
    """Sripati Bhava Chalit (trisecting quadrants from Asc/IC/Desc/MC)."""
    asc = ascmc[0] % 360.0
    mc = ascmc[1] % 360.0
    ic = (mc + 180.0) % 360.0
    desc = (asc + 180.0) % 360.0

    def arc(a, b):
        return (b - a) % 360.0

    q1 = arc(asc, ic) / 3.0
    q2 = arc(ic, desc) / 3.0
    q3 = arc(desc, mc) / 3.0
    q4 = arc(mc, asc) / 3.0

    # Bhava Madhyas (house midpoints 1..12)
    madhya = [
        asc,
        (asc + q1) % 360.0,
        (asc + 2 * q1) % 360.0,
        ic,
        (ic + q2) % 360.0,
        (ic + 2 * q2) % 360.0,
        desc,
        (desc + q3) % 360.0,
        (desc + 2 * q3) % 360.0,
        mc,
        (mc + q4) % 360.0,
        (mc + 2 * q4) % 360.0,
    ]
    # Sandhis (house start boundaries 1..12) = midpoint between prev madhya and current madhya
    sandhi = []
    for i in range(12):
        prev_m = madhya[(i - 1) % 12]
        curr_m = madhya[i]
        d = arc(prev_m, curr_m)
        sandhi.append((prev_m + d / 2.0) % 360.0)

    def get_chalit_house(plon):
        for i in range(12):
            s_start = sandhi[i]
            s_end = sandhi[(i + 1) % 12]
            span = arc(s_start, s_end)
            if arc(s_start, plon) < span:
                return i + 1
        return 1

    chalit = {}
    for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]:
        ch = get_chalit_house(pos[p]["lon"])
        d1h = pos[p]["house"]
        chalit[p] = {
            "d1_house": d1h, "chalit_house": ch, "shifted": (ch != d1h),
            "label": f"Shifted: H{d1h} → H{ch}" if ch != d1h else f"Same (H{d1h})"
        }
    return chalit, madhya

def calc_planetary_states(pos):
    """Computes Combustion (Asta), Baladi Avastha, Graha Yuddha, Gandanta, Pushkara Navamsa/Bhaga."""
    sun_lon = pos["Sun"]["lon"]
    comb_orbs = {
        "Moon": (12.0, 12.0), "Mars": (17.0, 17.0), "Mercury": (14.0, 12.0),
        "Jupiter": (11.0, 11.0), "Venus": (10.0, 8.0), "Saturn": (15.0, 15.0)
    }
    pushkara_nav_padas = {
        0: (7, 9), 4: (7, 9), 8: (7, 9),      # Fire
        1: (3, 5), 5: (3, 5), 9: (3, 5),      # Earth
        2: (6, 8), 6: (6, 8), 10: (6, 8),     # Air
        3: (1, 3), 7: (1, 3), 11: (1, 3),     # Water
    }
    pushkara_bhaga_deg = {0: 21, 4: 21, 8: 21, 1: 14, 5: 14, 9: 14, 2: 24, 6: 24, 10: 24, 3: 7, 7: 7, 11: 7}

    # Check Planetary War (Graha Yuddha) among Mars, Mercury, Jupiter, Venus, Saturn within 1.0 deg
    tara = ["Mars", "Mercury", "Jupiter", "Venus", "Saturn"]
    war_info = {p: "None" for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]}
    for i in range(len(tara)):
        for j in range(i + 1, len(tara)):
            p1, p2 = tara[i], tara[j]
            diff = abs((pos[p1]["lon"] - pos[p2]["lon"] + 180.0) % 360.0 - 180.0)
            if diff <= 1.0:
                # Smaller longitude wins in standard planetary war heuristic (unless Venus)
                if p1 == "Venus" or (p2 != "Venus" and pos[p1]["lon"] < pos[p2]["lon"]):
                    war_info[p1] = f"Winner vs {p2} ({diff:.2f}°)"
                    war_info[p2] = f"Loser vs {p1} ({diff:.2f}°)"
                else:
                    war_info[p2] = f"Winner vs {p1} ({diff:.2f}°)"
                    war_info[p1] = f"Loser vs {p2} ({diff:.2f}°)"

    states = {}
    for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]:
        pp = pos[p]
        deg = pp["deg"]
        sign = pp["sign"]

        # 1. Combustion
        if p in comb_orbs:
            dist_sun = abs((pp["lon"] - sun_lon + 180.0) % 360.0 - 180.0)
            orb = comb_orbs[p][1] if pp["retro"] else comb_orbs[p][0]
            is_combust = dist_sun <= orb
            comb_str = f"Combust (Asta, {dist_sun:.1f}° from Sun)" if is_combust else f"Clear ({dist_sun:.1f}°)"
        else:
            dist_sun = 0.0 if p == "Sun" else abs((pp["lon"] - sun_lon + 180.0) % 360.0 - 180.0)
            is_combust = False
            comb_str = "Self (Sun)" if p == "Sun" else "N/A (Node)"

        # 2. Baladi Avastha
        seg = min(4, int(deg // 6.0))
        odd_av = ["Bala (Infant)", "Kumara (Adolescent)", "Yuva (Youth - Full)", "Vriddha (Old)", "Mrita (Dormant)"]
        avastha = odd_av[seg] if sign % 2 == 0 else odd_av[4 - seg]

        # 3. Gandanta (Water end 26.67-30 or Fire start 0-3.33)
        is_gandanta = (sign in (3, 7, 11) and deg >= 26.6667) or (sign in (0, 4, 8) and deg <= 3.3333)
        gandanta_str = "YES (Gandanta Sandhi)" if is_gandanta else "No"

        # 4. Pushkara Navamsa & Pushkara Bhaga
        nav_part = int(deg // (30.0 / 9.0)) + 1
        is_pnav = nav_part in pushkara_nav_padas[sign]
        is_pbhaga = abs(deg - pushkara_bhaga_deg[sign]) <= 1.0
        if is_pnav and is_pbhaga:
            pushkara_str = "Pushkara Navamsa + Bhaga"
        elif is_pnav:
            pushkara_str = "Pushkara Navamsa"
        elif is_pbhaga:
            pushkara_str = "Pushkara Bhaga"
        else:
            pushkara_str = "No"

        # Overall State Verdict
        flags = []
        if is_combust: flags.append("Combust")
        if is_gandanta: flags.append("Gandanta")
        if "Loser" in war_info[p]: flags.append("War Loss")
        if "Mrita" in avastha: flags.append("Mrita")
        if is_pnav or is_pbhaga: flags.append("Pushkara")

        if is_combust or is_gandanta or "Loser" in war_info[p] or "Mrita" in avastha:
            lvl = "red"
            summary = f"{avastha.split(' ')[0]} | " + ", ".join(flags)
        elif (is_pnav or is_pbhaga) or ("Yuva" in avastha):
            lvl = "green"
            summary = f"{avastha.split(' ')[0]}" + (f" | {pushkara_str}" if (is_pnav or is_pbhaga) else " | Clear")
        else:
            lvl = "yellow"
            summary = f"{avastha.split(' ')[0]} | Clear"

        states[p] = {
            "combust": is_combust, "combust_str": comb_str, "dist_sun": round(dist_sun, 1),
            "avastha": avastha, "war": war_info[p], "gandanta": is_gandanta,
            "gandanta_str": gandanta_str, "pushkara": (is_pnav or is_pbhaga),
            "pushkara_str": pushkara_str, "level": lvl, "summary": summary
        }
    return states

def calc_panchang(jd, tz_offset, pos):
    """Computes Birth Panchang: Vara, Tithi, Nakshatra, Yoga, Karana, Dagdha Rashis, Chandra/Surya Lagna."""
    weekday = int(math.floor(jd + 1.5 + tz_offset / 24.0)) % 7
    vara_names = ["Sunday (Ravivara)", "Monday (Somavara)", "Tuesday (Mangalavara)",
                  "Wednesday (Budhavara)", "Thursday (Guruvara)", "Friday (Shukravara)", "Saturday (Shanivara)"]
    vara_lords = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn"]

    elong = (pos["Moon"]["lon"] - pos["Sun"]["lon"]) % 360.0
    tithi_idx = int(elong // 12.0) % 30  # 0..29
    paksha = "Shukla Paksha" if tithi_idx < 15 else "Krishna Paksha"
    tithi_num_15 = (tithi_idx % 15) + 1
    tithi_lord = TITHI_LORDS[tithi_idx % 8]
    dagdha_list = [SIGNS[s] for s in DAGDHA_RASHIS[tithi_num_15]]

    yoga_idx = int(((pos["Sun"]["lon"] + pos["Moon"]["lon"]) % 360.0) // (360.0 / 27.0)) % 27
    yoga_name = NITYA_YOGAS[yoga_idx]
    yoga_lvl = "red" if yoga_name in INAU_YOGAS else "green"

    karana_idx = int(elong // 6.0) % 60  # 0..59
    if karana_idx == 0: karana_name = "Kimstughna"
    elif karana_idx == 57: karana_name = "Shakuni"
    elif karana_idx == 58: karana_name = "Chatushpada"
    elif karana_idx == 59: karana_name = "Naga"
    else:
        mov = ["Bava", "Balava", "Kaulava", "Taitila", "Garaja", "Vanija", "Vishti (Bhadra)"]
        karana_name = mov[(karana_idx - 1) % 7]
    karana_lvl = "red" if "Vishti" in karana_name or karana_name in ("Shakuni", "Chatushpada", "Naga") else "green"

    mnak = pos["Moon"]["nak"]
    return {
        "vara": f"{vara_names[weekday]} (Lord: {vara_lords[weekday]})",
        "vara_lord": vara_lords[weekday],
        "tithi": f"{paksha} {TITHI_NAMES[tithi_idx]} (Lord: {tithi_lord})",
        "tithi_lvl": "yellow" if tithi_num_15 in (4, 9, 14) else ("red" if tithi_idx == 29 else "green"),
        "dagdha": ", ".join(dagdha_list) if dagdha_list else "None (Purnima/Amavasya)",
        "dagdha_signs": DAGDHA_RASHIS[tithi_num_15],
        "nakshatra": f"{mnak['name']} Pada {mnak['pada']} (Lord: {mnak['lord']} | {mnak['gana']}, {mnak['nadi']}, {mnak['yoni']})",
        "yoga": yoga_name, "yoga_lvl": yoga_lvl,
        "karana": karana_name, "karana_lvl": karana_lvl,
        "chandra_lagna": f"{SIGNS[pos['Moon']['sign']]} (H{pos['Moon']['house']} from Lagna)",
        "surya_lagna": f"{SIGNS[pos['Sun']['sign']]} (H{pos['Sun']['house']} from Lagna)",
    }

def calc_yogas_and_doshas(pos, vargas, shadbala, states):
    """Auto-detects key Vedic Yogas & Doshas including Cancellations (Parihar / Neecha Bhanga)."""
    lagna_sign = pos["Lagna"]["sign"]
    seven = ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn"]

    def lord_of(h):
        return SIGN_LORDS[(lagna_sign + h - 1) % 12]

    def aspects_planet(p_from, p_to):
        h1, h2 = pos[p_from]["house"], pos[p_to]["house"]
        diff = ((h2 - h1) % 12) + 1
        if diff == 7: return True
        if p_from == "Mars" and diff in (4, 8): return True
        if p_from == "Jupiter" and diff in (5, 9): return True
        if p_from == "Saturn" and diff in (3, 10): return True
        return False

    def is_linked(p1, p2):
        if p1 == p2: return True
        if pos[p1]["house"] == pos[p2]["house"]: return True
        if aspects_planet(p1, p2) and aspects_planet(p2, p1): return True
        # Parivartana (mutual sign exchange)
        if SIGN_LORDS[pos[p1]["sign"]] == p2 and SIGN_LORDS[pos[p2]["sign"]] == p1: return True
        return False

    items = []

    # 1. Raja Yoga (Kendra 1,4,7,10 & Trikona 1,5,9 lord link)
    kendra_lords = {lord_of(h) for h in (1, 4, 7, 10)}
    trikona_lords = {lord_of(h) for h in (1, 5, 9)}
    ry_pairs = []
    for kl in kendra_lords:
        for tl in trikona_lords:
            if kl != tl and is_linked(kl, tl):
                pair = tuple(sorted([kl, tl]))
                if pair not in ry_pairs:
                    ry_pairs.append(pair)
    if ry_pairs:
        p_str = ", ".join([f"{a}–{b}" for a, b in ry_pairs])
        items.append(("Raja Yoga (Kendra–Trikona)", "Yoga", "Active", f"Kendra–Trikona link(s): {p_str}. Brings rise, authority & status in their Dashas.", "green"))
    else:
        items.append(("Raja Yoga (Kendra–Trikona)", "Yoga", "Absent", "No direct Kendra–Trikona lord conjunction/exchange/mutual aspect.", "grey"))

    # 2. Dhana Yoga (2nd, 11th, 5th, 9th, 1st lord links)
    dhana_lords = [lord_of(h) for h in (1, 2, 5, 9, 11)]
    dy_pairs = []
    for i in range(len(dhana_lords)):
        for j in range(i + 1, len(dhana_lords)):
            a, b = dhana_lords[i], dhana_lords[j]
            if a != b and is_linked(a, b):
                pair = tuple(sorted([a, b]))
                if pair not in dy_pairs:
                    dy_pairs.append(pair)
    if dy_pairs:
        items.append(("Dhana Yoga (Wealth)", "Yoga", "Active", f"Wealth-house lord link(s): {', '.join([f'{a}–{b}' for a,b in dy_pairs[:4]])}. Supports income & asset growth.", "green"))
    else:
        items.append(("Dhana Yoga (Wealth)", "Yoga", "Absent", "No direct 2/11/5/9 lord linkage; wealth relies on SAV & Dasha timing.", "yellow"))

    # 3. Gajakesari Yoga (Jupiter in 1,4,7,10 from Moon)
    j_from_m = ((pos["Jupiter"]["sign"] - pos["Moon"]["sign"]) % 12) + 1
    if j_from_m in (1, 4, 7, 10):
        st = "Active (Strong)" if pos["Jupiter"]["dignity"] in ("Exalted","Own","Friend") else "Active (Moderate)"
        items.append(("Gajakesari Yoga", "Yoga", st, f"Jupiter is in {j_from_m}th from Moon (Kendra). Bestows wisdom, respect & protection.", "green"))
    else:
        items.append(("Gajakesari Yoga", "Yoga", "Absent", f"Jupiter is {j_from_m}th from Moon (not in Kendra 1/4/7/10).", "grey"))

    # 4. Pancha Mahapurusha Yoga
    mp_names = {"Mars": "Ruchaka", "Mercury": "Bhadra", "Jupiter": "Hamsa", "Venus": "Malavya", "Saturn": "Shasha"}
    mp_hits = []
    for p, yn in mp_names.items():
        if pos[p]["house"] in (1, 4, 7, 10) and pos[p]["dignity"] in ("Own", "Exalted"):
            mp_hits.append(f"{yn} ({p} in H{pos[p]['house']} {SIGNS[pos[p]['sign']]})")
    if mp_hits:
        items.append(("Pancha Mahapurusha Yoga", "Yoga", "Active", f"Formed: {', '.join(mp_hits)}. Major pillar of strength & recognition.", "green"))
    else:
        items.append(("Pancha Mahapurusha Yoga", "Yoga", "Absent", "No Mars/Mercury/Jupiter/Venus/Saturn in Own/Exalted sign in a Kendra.", "grey"))

    # 5. Budhaditya Yoga (with combustion check)
    if pos["Sun"]["house"] == pos["Mercury"]["house"]:
        if states["Mercury"]["combust"]:
            items.append(("Budhaditya Yoga", "Yoga", "Weakened (Combust)", f"Sun+Mercury in H{pos['Sun']['house']}, but Mercury is Combust ({states['Mercury']['dist_sun']}° from Sun).", "yellow"))
        else:
            items.append(("Budhaditya Yoga", "Yoga", "Active (Clean)", f"Sun+Mercury in H{pos['Sun']['house']} without combustion ({states['Mercury']['dist_sun']}° apart). Sharp intellect.", "green"))
    else:
        items.append(("Budhaditya Yoga", "Yoga", "Absent", f"Sun (H{pos['Sun']['house']}) and Mercury (H{pos['Mercury']['house']}) are in different houses.", "grey"))

    # 6. Viparita Raja Yoga
    vry_hits = []
    for h in (6, 8, 12):
        lh = lord_of(h)
        if pos[lh]["house"] in (6, 8, 12):
            vry_hits.append(f"H{h} lord {lh} in H{pos[lh]['house']}")
    if vry_hits:
        items.append(("Viparita Raja Yoga", "Yoga", "Active", f"{'; '.join(vry_hits)}. Sudden breakthroughs after initial struggle or obstacles.", "green"))
    else:
        items.append(("Viparita Raja Yoga", "Yoga", "Absent", "No 6/8/12 lord placed in 6/8/12.", "grey"))

    # 7. Neecha Bhanga Raja Yoga (Debilitated planet check)
    debil_p = [p for p in seven if pos[p]["dignity"] == "Debil."]
    if not debil_p:
        items.append(("Neecha Bhanga Check", "Yoga", "Not Needed", "No planet is debilitated in D1 Rasi chart.", "green"))
    else:
        nb_notes = []
        any_unbroken = False
        for p in debil_p:
            disp = SIGN_LORDS[pos[p]["sign"]]
            ex_lord = [k for k, v in EXALT_SIGN.items() if v == pos[p]["sign"]]
            reasons = []
            if pos[disp]["house"] in (1, 4, 7, 10): reasons.append(f"dispositor {disp} in Kendra H{pos[disp]['house']}")
            if ((pos[disp]["sign"] - pos["Moon"]["sign"]) % 12) + 1 in (1, 4, 7, 10): reasons.append(f"{disp} in Kendra from Moon")
            if aspects_planet(disp, p): reasons.append(f"aspected by dispositor {disp}")
            if vargas[9][p]["dignity"] in ("Exalted", "Own"): reasons.append(f"strong in D9 ({vargas[9][p]['dignity']})")
            if reasons:
                nb_notes.append(f"{p} (Debil.) → CANCELLED ({', '.join(reasons)})")
            else:
                any_unbroken = True
                nb_notes.append(f"{p} (Debil.) → Uncancelled (needs careful Upay)")
        items.append(("Neecha Bhanga Raja Yoga", "Yoga", "Cancelled / Protected" if not any_unbroken else "Partial / Uncancelled", "; ".join(nb_notes), "green" if not any_unbroken else "red"))

    # 8. Vargottama Planets
    varg_p = [p for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"] if vargas[1][p]["sign"] == vargas[9][p]["sign"]]
    if varg_p:
        items.append(("Vargottama Strength (D1=D9)", "Yoga", f"{len(varg_p)} Planet(s)", f"{', '.join(varg_p)} hold identical sign in D1 & D9 — deeply reliable results.", "green"))
    else:
        items.append(("Vargottama Strength (D1=D9)", "Yoga", "None", "No planet is Vargottama.", "grey"))

    # --- DOSHAS (WITH CANCELLATIONS) ---
    # 9. Manglik (Kuja) Dosha
    mh = pos["Mars"]["house"]
    m_from_moon = ((pos["Mars"]["sign"] - pos["Moon"]["sign"]) % 12) + 1
    is_manglik_lagna = mh in (1, 2, 4, 7, 8, 12)
    is_manglik_moon = m_from_moon in (1, 2, 4, 7, 8, 12)
    if not is_manglik_lagna and not is_manglik_moon:
        items.append(("Manglik Dosha (Kuja)", "Dosha", "Absent (Clear)", f"Mars in H{mh} from Lagna & H{m_from_moon} from Moon — Non-Manglik.", "green"))
    else:
        cancels = []
        if pos["Mars"]["dignity"] in ("Own", "Exalted"): cancels.append(f"Mars in {pos['Mars']['dignity']} sign")
        if pos["Mars"]["house"] == pos["Jupiter"]["house"] or aspects_planet("Jupiter", "Mars"): cancels.append("Jupiter conjunction/aspect on Mars")
        if pos["Mars"]["sign"] in (4, 10): cancels.append("Mars in Leo/Aquarius exception")
        if cancels:
            items.append(("Manglik Dosha (Kuja)", "Dosha", "Present — CANCELLED (Parihar)", f"Mars H{mh} (Lagna) / H{m_from_moon} (Moon), but cancelled by: {', '.join(cancels)}.", "yellow"))
        else:
            items.append(("Manglik Dosha (Kuja)", "Dosha", "Active", f"Mars in H{mh} (Lagna) / H{m_from_moon} (Moon). Match charts carefully & consider Mars remedies.", "red"))

    # 10. Kaal Sarp Yoga
    r_lon, k_lon = pos["Rahu"]["lon"], pos["Ketu"]["lon"]
    arc_rk = [(pos[p]["lon"] - r_lon) % 360.0 for p in seven]
    all_one_side = all(a < 180.0 for a in arc_rk) or all(a > 180.0 for a in arc_rk)
    if all_one_side:
        items.append(("Kaal Sarp Yoga", "Dosha", "Active", "All 7 planets lie on one side of the Rahu–Ketu axis. Intense karmic focus.", "red"))
    else:
        items.append(("Kaal Sarp Yoga", "Dosha", "Absent (Clear)", "Planets are distributed across both sides of the Rahu–Ketu axis.", "green"))

    # 11. Pitra Dosha
    h9_lord = lord_of(9)
    pitra_hits = []
    if pos["Sun"]["house"] in (pos["Rahu"]["house"], pos["Ketu"]["house"]): pitra_hits.append("Sun with Rahu/Ketu")
    if pos["Sun"]["house"] == pos["Saturn"]["house"]: pitra_hits.append("Sun with Saturn")
    if pos[h9_lord]["house"] in (pos["Rahu"]["house"], pos["Ketu"]["house"]): pitra_hits.append(f"9th lord {h9_lord} with Rahu/Ketu")
    if pitra_hits:
        items.append(("Pitra Dosha", "Dosha", "Indicated", f"{'; '.join(pitra_hits)}. Ancestral gratitude & Pitru tarpan/daan helpful.", "yellow"))
    else:
        items.append(("Pitra Dosha", "Dosha", "Absent (Clear)", "Sun and 9th lord are free from direct Rahu/Ketu/Saturn conjunction.", "green"))

    # 12. Grahan Yoga (Eclipse)
    gr_hits = []
    if pos["Sun"]["house"] in (pos["Rahu"]["house"], pos["Ketu"]["house"]): gr_hits.append(f"Sun in H{pos['Sun']['house']} with Node")
    if pos["Moon"]["house"] in (pos["Rahu"]["house"], pos["Ketu"]["house"]): gr_hits.append(f"Moon in H{pos['Moon']['house']} with Node")
    if gr_hits:
        items.append(("Grahan Yoga (Eclipse)", "Dosha", "Active", f"{'; '.join(gr_hits)}. Watch confidence/emotional clarity during Node Dashas.", "red"))
    else:
        items.append(("Grahan Yoga (Eclipse)", "Dosha", "Absent (Clear)", "Neither Sun nor Moon is conjoined with Rahu or Ketu.", "green"))

    # 13. Kemadruma Yoga + Cancellation
    m_sign = pos["Moon"]["sign"]
    adj_planets = [p for p in ["Mars","Mercury","Jupiter","Venus","Saturn"] if pos[p]["sign"] in ((m_sign - 1) % 12, (m_sign + 1) % 12)]
    if adj_planets:
        items.append(("Kemadruma Yoga", "Dosha", "Absent (Clear)", f"Flanked by {', '.join(adj_planets)} in 2nd/12th from Moon.", "green"))
    else:
        k_cancels = []
        if any(pos[p]["house"] in (1, 4, 7, 10) for p in ["Mars","Mercury","Jupiter","Venus","Saturn"]): k_cancels.append("planets in Kendra from Lagna")
        if any(((pos[p]["sign"] - m_sign) % 12) + 1 in (1, 4, 7, 10) for p in ["Mars","Mercury","Jupiter","Venus","Saturn"]): k_cancels.append("planet in Kendra from Moon")
        if aspects_planet("Jupiter", "Moon"): k_cancels.append("Jupiter aspects Moon")
        if k_cancels:
            items.append(("Kemadruma Yoga", "Dosha", "Present — CANCELLED (Bhanga)", f"No planets in 2/12 from Moon, but cancelled by: {', '.join(k_cancels)}.", "yellow"))
        else:
            items.append(("Kemadruma Yoga", "Dosha", "Active", "Moon isolated in 2nd/12th without Kendra support — emotional self-reliance needed.", "red"))

    # 14. Guru Chandal Yoga
    if pos["Jupiter"]["house"] in (pos["Rahu"]["house"], pos["Ketu"]["house"]):
        node = "Rahu" if pos["Jupiter"]["house"] == pos["Rahu"]["house"] else "Ketu"
        items.append(("Guru Chandal Yoga", "Dosha", "Active", f"Jupiter conjoined {node} in H{pos['Jupiter']['house']}. Unconventional wisdom; stay ethical.", "yellow"))
    else:
        items.append(("Guru Chandal Yoga", "Dosha", "Absent (Clear)", "Jupiter is not conjoined with Rahu or Ketu.", "green"))

    # 15. Vish Yoga (Saturn + Moon)
    if pos["Saturn"]["house"] == pos["Moon"]["house"]:
        items.append(("Vish Yoga (Saturn–Moon)", "Dosha", "Active", f"Saturn+Moon in H{pos['Moon']['house']}. Guard against overthinking; regular meditation helps.", "red"))
    else:
        items.append(("Vish Yoga (Saturn–Moon)", "Dosha", "Absent (Clear)", "Saturn and Moon are in separate houses.", "green"))

    return items

def calc_jaimini_karakas(pos, vargas, shadbala):
    """7-Planet Jaimini Chara Karakas sorted by descending degree in sign + Karakamsa."""
    seven = ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn"]
    ranked = sorted(seven, key=lambda p: -pos[p]["deg"])
    roles = [
        ("AK", "Atmakaraka", "Soul, core life purpose & spiritual path"),
        ("AmK", "Amatyakaraka", "Career, profession, advisors & status"),
        ("BK", "Bhratrukaraka", "Siblings, guru, father & courage"),
        ("MK", "Matrukaraka", "Mother, home, property & education"),
        ("PK", "Putrakaraka", "Children, creativity, intellect & followers"),
        ("GK", "Gnatikaraka", "Obstacles, health tests, rivals & service"),
        ("DK", "Darakaraka", "Spouse, marriage & business partnerships"),
    ]
    out = []
    for idx, p in enumerate(ranked):
        code, full, theme = roles[idx]
        d9 = vargas[9][p]
        out.append({
            "code": code, "role": full, "planet": p, "deg": round(pos[p]["deg"], 2),
            "d1": f"{SIGNS[pos[p]['sign']]} H{pos[p]['house']} ({pos[p]['dignity']})",
            "d9": f"{SIGNS[d9['sign']]} H{d9['house']} ({d9['dignity']})",
            "d1_dig": pos[p]["dignity"], "d9_dig": d9["dignity"],
            "ratio": shadbala[p]["ratio"], "theme": theme
        })
    karakamsa_sign = vargas[9][ranked[0]]["sign"]
    return out, SIGNS[karakamsa_sign]

def calc_yogini_timeline(birth_dt, moon_lon):
    """Computes Yogini Dasha (36-year cycle) covering birth to birth+108 years."""
    nak_len = 360.0 / 27.0
    nak_num = int((moon_lon % 360.0) / nak_len) + 1  # 1..27
    frac_rem = 1.0 - ((moon_lon % nak_len) / nak_len)
    start_idx = ((nak_num + 3) % 8) - 1  # 0..7 (if 0 -> -1 -> 7 = Sankata)
    if start_idx < 0:
        start_idx = 7

    elapsed_days = (1.0 - frac_rem) * YOGINI_ORDER[start_idx][2] * 365.25
    cur = birth_dt - timedelta(days=elapsed_days)
    timeline = []
    for cycle in range(3):
        for i in range(8):
            yname, ylord, yrs = YOGINI_ORDER[(start_idx + i) % 8]
            end = cur + timedelta(days=yrs * 365.25)
            timeline.append((yname, ylord, yrs, cur, end))
            cur = end
    return timeline

def eval_sade_sati_and_double_transit(natal_lagna_sign, natal_moon_sign, sat_sign, jup_sign):
    """Computes Sade Sati / Dhaiya phase and Saturn+Jupiter Double Transit active houses."""
    sat_from_moon = ((sat_sign - natal_moon_sign) % 12) + 1
    if sat_from_moon == 12:
        ss_str, ss_lvl = f"Sade Sati — Phase 1 Rising (Sat in {SIGNS[sat_sign]}, 12th from Moon)", "red"
    elif sat_from_moon == 1:
        ss_str, ss_lvl = f"Sade Sati — Phase 2 Peak (Sat in {SIGNS[sat_sign]}, on Moon)", "red"
    elif sat_from_moon == 2:
        ss_str, ss_lvl = f"Sade Sati — Phase 3 Setting (Sat in {SIGNS[sat_sign]}, 2nd from Moon)", "red"
    elif sat_from_moon == 4:
        ss_str, ss_lvl = f"Dhaiya — Kantaka Shani (Sat in {SIGNS[sat_sign]}, 4th from Moon)", "yellow"
    elif sat_from_moon == 8:
        ss_str, ss_lvl = f"Dhaiya — Ashtama Shani (Sat in {SIGNS[sat_sign]}, 8th from Moon)", "yellow"
    else:
        ss_str, ss_lvl = f"Clear (Sat in {SIGNS[sat_sign]}, {sat_from_moon}th from Moon)", "green"

    sat_h = ((sat_sign - natal_lagna_sign) % 12) + 1
    jup_h = ((jup_sign - natal_lagna_sign) % 12) + 1
    sat_infl = {sat_h, ((sat_h + 2 - 1) % 12) + 1, ((sat_h + 6 - 1) % 12) + 1, ((sat_h + 9 - 1) % 12) + 1}
    # Saturn aspects 3rd, 7th, 10th from itself:
    sat_infl = {sat_h, ((sat_h + 2) % 12) or 12, ((sat_h + 6) % 12) or 12, ((sat_h + 9) % 12) or 12}
    # Jupiter aspects 5th, 7th, 9th from itself:
    jup_infl = {jup_h, ((jup_h + 4) % 12) or 12, ((jup_h + 6) % 12) or 12, ((jup_h + 8) % 12) or 12}
    dt_houses = sorted(sat_infl.intersection(jup_infl))
    if dt_houses:
        dt_str = ", ".join([f"H{h} ({HOUSE_THEMES_SHORT[h-1].split(',')[0]})" for h in dt_houses])
        good_h = any(h in (1, 2, 4, 5, 7, 9, 10, 11) for h in dt_houses)
        dt_lvl = "green" if good_h else "yellow"
    else:
        dt_str, dt_lvl = f"No overlap (Sat H{sat_h}, Jup H{jup_h})", "grey"
    return ss_str, ss_lvl, dt_str, dt_lvl

def calc_ashtakavarga(pos):
    bav = {}
    sav = [0] * 12
    for target in ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn"]:
        arr = [0] * 12
        for ref_p, houses in BAV_RULES[target].items():
            ref_sign = pos[ref_p]["sign"]
            for h in houses:
                s = (ref_sign + h - 1) % 12
                arr[s] += 1
        bav[target] = arr
        for s in range(12):
            sav[s] += arr[s]
    return bav, sav

def calc_panchadha_maitri(pos):
    planets = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu", "Ketu"]
    matrix = {}
    tatkalika_friends = {}
    for p1 in planets:
        matrix[p1] = {}
        tf = []
        s1 = pos[p1]["sign"]
        for p2 in planets:
            if p1 == p2:
                matrix[p1][p2] = "— (Self)"
                continue
            s2 = pos[p2]["sign"]
            diff = ((s2 - s1) % 12) + 1
            is_temp_friend = diff in (2, 3, 4, 10, 11, 12)
            if is_temp_friend:
                tf.append(f"{p2} (H{pos[p2]['house']})")
            temp_val = 1 if is_temp_friend else -1
            nat_val = NAT_REL[p1][p2]
            comp = nat_val + temp_val
            if comp >= 2: label = "Adhi Mitra (Best Friend)"
            elif comp == 1: label = "Mitra (Friend)"
            elif comp == 0: label = "Sama (Neutral)"
            elif comp == -1: label = "Shatru (Enemy)"
            else: label = "Adhi Shatru (Bitter Enemy)"
            matrix[p1][p2] = label
        tatkalika_friends[p1] = ", ".join(tf) if tf else "None"
    return matrix, tatkalika_friends

def aspect_drishti_virupa(diff_deg):
    d = diff_deg % 360.0
    if d < 30 or d >= 300: return 0.0
    if 30 <= d < 60: return (d - 30.0) / 2.0
    if 60 <= d < 90: return 15.0 + (d - 60.0)
    if 90 <= d < 120: return 45.0 - (d - 90.0) / 2.0
    if 120 <= d < 150: return 30.0 - (d - 120.0)
    if 150 <= d < 180: return (d - 150.0) * 2.0
    if 180 <= d < 300: return (300.0 - d) / 2.0
    return 0.0

def calc_shadbala_and_bhavabala(jd, lat, lon, tz_offset, pos, ascmc):
    asc = pos["Lagna"]["lon"]
    mc = ascmc[1] % 360.0
    ic = (mc + 180.0) % 360.0
    desc = (asc + 180.0) % 360.0
    seven = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn"]
    lagna_sign = pos["Lagna"]["sign"]

    y, m, d, ut_h = swe.revjul(jd)
    local_h = (ut_h + tz_offset) % 24.0
    weekday = int(math.floor(jd + 1.5 + tz_offset / 24.0)) % 7
    weekday_lords = ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn"]
    day_lord = weekday_lords[weekday]

    elong = (pos["Moon"]["lon"] - pos["Sun"]["lon"]) % 360.0
    if elong > 180.0:
        elong = 360.0 - elong
    paksha_base = (elong / 180.0) * 60.0

    shadbala = {}
    for p in seven:
        plon = pos[p]["lon"]
        psign = pos[p]["sign"]
        pdeg = pos[p]["deg"]

        edeg = EXALT_DEG[p]
        deb_deg = (edeg + 180.0) % 360.0
        dist_deb = abs((plon - deb_deg + 180.0) % 360.0 - 180.0)
        uchcha = dist_deb / 3.0

        sv_pts = 0.0
        for vd in (1, 2, 3, 7, 9, 12, 30):
            vs, _ = varga_longitude(plon, vd)
            dig = get_dignity(p, vs)
            if vd == 1 and MOOLTRIKONA.get(p) == vs: sv_pts += 45.0
            elif dig in ("Own", "Exalted"): sv_pts += 30.0
            elif dig == "Friend": sv_pts += 22.5
            elif dig == "Neutral": sv_pts += 15.0
            elif dig == "Enemy": sv_pts += 7.5
            else: sv_pts += 3.75

        vs9, _ = varga_longitude(plon, 9)
        is_fem = p in ("Moon", "Venus")
        ojha = 0.0
        for s_check in (psign, vs9):
            if is_fem and (s_check % 2 == 1): ojha += 15.0
            elif (not is_fem) and (s_check % 2 == 0): ojha += 15.0

        h = pos[p]["house"]
        kendradi = 60.0 if h in (1, 4, 7, 10) else (30.0 if h in (2, 5, 8, 11) else 15.0)

        drek_part = int(pdeg // 10)
        drekkana = 0.0
        if p in ("Sun", "Jupiter", "Mars") and drek_part == 0: drekkana = 15.0
        elif p in ("Moon", "Venus") and drek_part == 1: drekkana = 15.0
        elif p in ("Mercury", "Saturn") and drek_part == 2: drekkana = 15.0

        sthaana = uchcha + sv_pts + ojha + kendradi + drekkana

        if p in ("Jupiter", "Mercury"): zero_pt = desc
        elif p in ("Sun", "Mars"): zero_pt = ic
        elif p == "Saturn": zero_pt = asc
        else: zero_pt = mc
        dig_arc = abs((plon - zero_pt + 180.0) % 360.0 - 180.0)
        dig_bala = dig_arc / 3.0

        dist_mid = min(local_h, 24.0 - local_h)
        if p == "Mercury": nath = 60.0
        elif p in ("Sun", "Jupiter", "Venus"): nath = (dist_mid / 12.0) * 60.0
        else: nath = ((12.0 - dist_mid) / 12.0) * 60.0

        is_ben = p in ("Moon", "Mercury", "Jupiter", "Venus")
        paksha = paksha_base if is_ben else (60.0 - paksha_base)
        if p == "Moon": paksha *= 2.0

        tribhaga = 60.0 if p == "Jupiter" else 0.0
        if 6 <= local_h < 10 and p == "Mercury": tribhaga = 60.0
        elif 10 <= local_h < 14 and p == "Sun": tribhaga = 60.0
        elif 14 <= local_h < 18 and p == "Saturn": tribhaga = 60.0
        elif 18 <= local_h < 22 and p == "Moon": tribhaga = 60.0
        elif (22 <= local_h or local_h < 2) and p == "Venus": tribhaga = 60.0
        elif 2 <= local_h < 6 and p == "Mars": tribhaga = 60.0

        vara = 45.0 if p == day_lord else 0.0
        pid = dict(SWE_PLANETS)[p]
        eq, _ = swe.calc_ut(jd, pid, swe.FLG_EQUATORIAL)
        decl = eq[1]
        if p in ("Sun", "Mars", "Jupiter", "Venus"): ayana = (24.0 + decl) / 48.0 * 60.0
        elif p in ("Moon", "Saturn"): ayana = (24.0 - decl) / 48.0 * 60.0
        else: ayana = (24.0 + abs(decl)) / 48.0 * 60.0
        ayana = max(0.0, min(60.0, ayana))
        if p == "Sun": ayana *= 2.0

        kaala = nath + paksha + tribhaga + vara + ayana

        if p in ("Sun", "Moon"):
            cheshta = 0.0
        else:
            mean_speeds = {"Mars": 0.524, "Mercury": 1.383, "Jupiter": 0.083, "Venus": 1.2, "Saturn": 0.033}
            spd = pos[p]["speed"]
            if spd < 0:
                cheshta = 52.0 + min(8.0, abs(spd / mean_speeds[p]) * 8.0)
            else:
                ratio_s = min(1.5, spd / mean_speeds[p])
                cheshta = max(7.5, 45.0 - ratio_s * 20.0)

        naisargika = NAISARGIKA_BALA[p]

        drik = 0.0
        for p2 in seven:
            if p2 == p: continue
            diff = (plon - pos[p2]["lon"]) % 360.0
            val = aspect_drishti_virupa(diff)
            if p2 == "Mars" and (85 <= diff <= 125 or 205 <= diff <= 245): val = max(val, 60.0)
            elif p2 == "Jupiter" and (115 <= diff <= 155 or 235 <= diff <= 275): val = max(val, 60.0)
            elif p2 == "Saturn" and (55 <= diff <= 95 or 265 <= diff <= 305): val = max(val, 60.0)
            is_p2_ben = p2 in ("Jupiter", "Venus", "Mercury") or (p2 == "Moon" and elong >= 90)
            drik += (val / 4.0) if is_p2_ben else -(val / 4.0)

        total = sthaana + dig_bala + kaala + cheshta + naisargika + drik
        ratio = total / SHADBALA_MIN[p]
        shadbala[p] = {
            "sthaana": round(sthaana, 2), "dig": round(dig_bala, 2), "kaala": round(kaala, 2),
            "cheshta": round(cheshta, 2), "naisargika": round(naisargika, 2), "drik": round(drik, 2),
            "total": round(total, 2), "rupas": round(total / 60.0, 2), "ratio": round(ratio, 2)
        }

    bhava_list = []
    for h in range(1, 13):
        s_idx = (lagna_sign + h - 1) % 12
        lord = SIGN_LORDS[s_idx]
        bhavadhipati = shadbala[lord]["total"]
        if s_idx in (2, 5, 6, 10, 8): best_h = 1
        elif s_idx in (3, 11): best_h = 4
        elif s_idx == 7: best_h = 7
        else: best_h = 10
        dist_h = abs(((h - best_h + 6) % 12) - 6)
        bhavadig = round((6 - dist_h) * 10.0, 2)

        cusp_lon = (asc + (h - 1) * 30.0) % 360.0
        bhavadrishti = 0.0
        for p2 in seven:
            diff = (cusp_lon - pos[p2]["lon"]) % 360.0
            val = aspect_drishti_virupa(diff)
            if p2 == "Mars" and (85 <= diff <= 125 or 205 <= diff <= 245): val = max(val, 60.0)
            elif p2 == "Jupiter" and (115 <= diff <= 155 or 235 <= diff <= 275): val = max(val, 60.0)
            elif p2 == "Saturn" and (55 <= diff <= 95 or 265 <= diff <= 305): val = max(val, 60.0)
            if p2 in ("Jupiter", "Mercury"): bhavadrishti += val
            elif p2 in ("Venus", "Moon"): bhavadrishti += val / 4.0
            else: bhavadrishti -= val / 4.0

        tot = round(bhavadhipati + bhavadig + bhavadrishti, 2)
        bhava_list.append({
            "house": h, "bhavadhipati": round(bhavadhipati, 2), "bhavadig": bhavadig,
            "bhavadrishti": round(bhavadrishti, 2), "total": tot, "rupas": round(tot / 60.0, 2)
        })

    ranked = sorted(bhava_list, key=lambda x: -x["total"])
    for idx, item in enumerate(ranked, 1):
        item["rank"] = idx
    bhavabala = {item["house"]: item for item in bhava_list}
    return shadbala, bhavabala

def calc_vimshottari_timeline(birth_dt, moon_lon):
    nak_len = 360.0 / 27.0
    nak_idx = int((moon_lon % 360.0) / nak_len) % 27
    frac_rem = 1.0 - ((moon_lon % nak_len) / nak_len)
    start_lord = NAKSHATRAS[nak_idx][1]
    start_idx = VIM_ORDER.index(start_lord)

    elapsed_days = (1.0 - frac_rem) * VIM_YEARS[start_lord] * 365.25
    cur = birth_dt - timedelta(days=elapsed_days)

    timeline = []
    for i in range(9):
        md = VIM_ORDER[(start_idx + i) % 9]
        md_days = VIM_YEARS[md] * 365.25
        md_idx = VIM_ORDER.index(md)
        ad_cur = cur
        for j in range(9):
            ad = VIM_ORDER[(md_idx + j) % 9]
            ad_days = md_days * (VIM_YEARS[ad] / 120.0)
            ad_idx = VIM_ORDER.index(ad)
            pd_cur = ad_cur
            for k in range(9):
                pd = VIM_ORDER[(ad_idx + k) % 9]
                pd_days = ad_days * (VIM_YEARS[pd] / 120.0)
                pd_end = pd_cur + timedelta(days=pd_days)
                timeline.append((md, ad, pd, pd_cur, pd_end))
                pd_cur = pd_end
            ad_cur += timedelta(days=ad_days)
        cur += timedelta(days=md_days)
    return timeline

def get_dasha_at(timeline, dt):
    for md, ad, pd, s, e in timeline:
        if s <= dt < e:
            return md, ad, pd
    return timeline[-1][0], timeline[-1][1], timeline[-1][2]

def functional_nature(lagna_sign, planet):
    if planet in ("Rahu", "Ketu"):
        return ("Neutral", "Shadow planet — gives results of its sign lord and aspects.")
    ruled = [h for h in range(1, 13) if SIGN_LORDS[(lagna_sign + h - 1) % 12] == planet]
    is_trikona = any(h in (1, 5, 9) for h in ruled)
    is_kendra = any(h in (4, 7, 10) for h in ruled)
    is_trishadaya = any(h in (3, 6, 11) for h in ruled)
    is_dusthana = any(h in (6, 8, 12) for h in ruled)

    h_str = " & ".join([f"{h}th" if h > 3 else ["1st","2nd","3rd"][h-1] for h in ruled])
    if is_trikona and is_kendra: return ("Functional benefic", f"Yogakaraka — rules Kendra & Trikona ({h_str}).")
    if 1 in ruled: return ("Functional benefic", f"Lagna lord ({h_str}) — always supportive.")
    if is_trikona: return ("Functional benefic", f"Trikona lord ({h_str}) — brings grace & fortune.")
    if is_trishadaya and not is_trikona: return ("Functional malefic", f"Rules Trishadaya house ({h_str}) — gains through effort.")
    if is_kendra and planet in ("Jupiter", "Venus", "Mercury"): return ("Mixed", f"Kendradhipati ({h_str}) — benefic ruling Kendra(s).")
    if 2 in ruled: return ("Neutral", f"Rules 2nd house (Maraka) ({h_str}).")
    if is_dusthana: return ("Functional malefic", f"Rules Dusthana ({h_str}).")
    return ("Neutral", f"Rules {h_str}.")

def analyze_chart(name, birth_dt, tz_offset, place, lat, lon, start_year=2027):
    ut_h = birth_dt.hour + birth_dt.minute / 60.0 + birth_dt.second / 3600.0 - tz_offset
    jd = swe.julday(birth_dt.year, birth_dt.month, birth_dt.day, ut_h)
    pos, cusps, ascmc = calc_positions(jd, lat, lon)
    bav, sav = calc_ashtakavarga(pos)
    panchadha, tatkalika = calc_panchadha_maitri(pos)
    shadbala, bhavabala = calc_shadbala_and_bhavabala(jd, lat, lon, tz_offset, pos, ascmc)
    timeline = calc_vimshottari_timeline(birth_dt, pos["Moon"]["lon"])
    chalit, bhava_madhya = calc_bhava_chalit(pos, ascmc)
    states = calc_planetary_states(pos)
    panchang = calc_panchang(jd, tz_offset, pos)

    varga_divs = [1, 2, 3, 4, 7, 9, 10, 12, 16, 20, 24, 27, 30, 40, 45, 60]
    vargas = {}
    for d in varga_divs:
        vargas[d] = {}
        l_sign, l_lon = varga_longitude(pos["Lagna"]["lon"], d)
        vargas[d]["Lagna"] = {"sign": l_sign, "house": 1, "lon": l_lon, "nak": get_nakshatra_info(l_lon)}
        for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]:
            vs, vlon = varga_longitude(pos[p]["lon"], d)
            vargas[d][p] = {
                "sign": vs, "house": ((vs - l_sign) % 12) + 1, "dignity": get_dignity(p, vs),
                "lon": vlon, "nak": get_nakshatra_info(vlon)
            }

    yogas_doshas = calc_yogas_and_doshas(pos, vargas, shadbala, states)
    jaimini_karakas, karakamsa = calc_jaimini_karakas(pos, vargas, shadbala)
    yogini_timeline = calc_yogini_timeline(birth_dt, pos["Moon"]["lon"])

    lagna_sign = pos["Lagna"]["sign"]
    moon_sign = pos["Moon"]["sign"]
    planner = []
    for yr in range(start_year, start_year + 10):
        for mo in range(1, 13):
            snap = datetime(yr, mo, 15, 12, 0, 0)
            m_start = datetime(yr, mo, 1, 0, 0, 0)
            m_end = datetime(yr + (1 if mo == 12 else 0), 1 if mo == 12 else mo + 1, 1, 0, 0, 0)
            md, ad, pd = get_dasha_at(timeline, snap)
            changes = []
            for t_md, t_ad, t_pd, s, e in timeline:
                if m_start <= s < m_end:
                    prev_md, prev_ad, prev_pd = get_dasha_at(timeline, s - timedelta(hours=1))
                    if t_md != prev_md: changes.append(f"MD→{t_md} {s.strftime('%d %b')}")
                    elif t_ad != prev_ad: changes.append(f"AD→{t_ad} {s.strftime('%d %b')}")
                    elif t_pd != prev_pd: changes.append(f"PD→{t_pd} {s.strftime('%d %b')}")
            change_str = "; ".join(changes) if changes else "—"

            t_jd = swe.julday(yr, mo, 15, 12.0 - tz_offset)
            t_pos, _, _ = calc_positions(t_jd, lat, lon)

            def eval_transit(pl):
                tp = t_pos[pl]
                tsign = tp["sign"]
                thouse = ((tsign - lagna_sign) % 12) + 1
                tdeg = int(round(tp["deg"]))
                tsav = sav[tsign]
                tdig = get_dignity(pl, tsign)
                tbav = bav[pl][tsign] if pl in bav else "n/a"
                n_ratio = shadbala[pl]["ratio"] if pl in shadbala else "n/a"
                tnak = tp["nak"]
                nnak = pos[pl]["nak"]
                t_rel = NAT_REL[pl][tnak["lord"]]
                t_rel_s = "Own nak." if tnak["lord"] == pl else ("Friend" if t_rel == 1 else ("Enemy" if t_rel == -1 else "Neutral"))
                n_rel = NAT_REL[pl][nnak["lord"]]
                n_rel_s = "Own nak." if nnak["lord"] == pl else ("Friend" if n_rel == 1 else ("Enemy" if n_rel == -1 else "Neutral"))

                score = 0
                if tdig in ("Exalted", "Own"): score += 2
                elif tdig == "Friend": score += 1
                elif tdig == "Enemy": score -= 1
                elif tdig == "Debil.": score -= 2
                if isinstance(tbav, int):
                    if tbav >= 5: score += 1
                    elif tbav <= 2: score -= 1
                if tsav >= 28: score += 1
                elif tsav <= 24: score -= 1
                if isinstance(n_ratio, float):
                    if n_ratio >= 1.0: score += 1
                    elif n_ratio < 0.9: score -= 1
                if t_rel_s in ("Own nak.", "Friend"): score += 1
                elif t_rel_s == "Enemy": score -= 1

                r_tag = " (R)" if tp["retro"] else ""
                place_str = f"{pl}: {SIGNS[tsign]} {tdeg}° H{thouse}{r_tag} (SAV {tsav}) – {tdig}"
                return {
                    "planet": pl, "house": thouse, "sign": SIGNS[tsign], "place_str": place_str,
                    "ratio": n_ratio, "bav": tbav, "sav": tsav, "score": score,
                    "nnak_str": f"{nnak['name']} P{nnak['pada']} ({nnak['lord']}) – {n_rel_s}",
                    "tnak_str": f"{tnak['name']} P{tnak['pada']} ({tnak['lord']}) – {t_rel_s}",
                    "n_rel_s": n_rel_s, "t_rel_s": t_rel_s,
                    "tnak_name": tnak["name"], "tnak_kara": tnak["karakatva"]
                }

            md_i, ad_i, pd_i = eval_transit(md), eval_transit(ad), eval_transit(pd)
            avg_score = round((md_i["score"] + ad_i["score"] + pd_i["score"]) / 3.0, 2)
            verdict = "Favourable" if avg_score >= 1.5 else ("Challenging" if avg_score <= 0.5 else "Mixed")
            weakest = min([md_i, ad_i, pd_i], key=lambda x: x["score"])["planet"]

            ss_str, ss_lvl, dt_str, dt_lvl = eval_sade_sati_and_double_transit(
                lagna_sign, moon_sign, t_pos["Saturn"]["sign"], t_pos["Jupiter"]["sign"]
            )

            planner.append({
                "month_dt": m_start, "snap_dt": snap, "changes": change_str,
                "md": md_i, "ad": ad_i, "pd": pd_i,
                "avg_score": avg_score, "verdict": verdict, "weakest": weakest,
                "sade_sati_str": ss_str, "sade_sati_lvl": ss_lvl,
                "double_transit_str": dt_str, "double_transit_lvl": dt_lvl
            })

    return {
        "name": name, "birth_dt": birth_dt, "tz_offset": tz_offset, "place": place,
        "lat": lat, "lon": lon, "pos": pos, "bav": bav, "sav": sav,
        "panchadha": panchadha, "tatkalika": tatkalika,
        "shadbala": shadbala, "bhavabala": bhavabala,
        "vargas": vargas, "timeline": timeline, "planner": planner,
        "chalit": chalit, "states": states, "panchang": panchang,
        "yogas_doshas": yogas_doshas, "jaimini_karakas": jaimini_karakas,
        "karakamsa": karakamsa, "yogini_timeline": yogini_timeline
    }

if __name__ == "__main__":
    data = analyze_chart("Jaykishan", datetime(1980, 2, 14, 14, 9, 30), 5.5, "Sikar", 27.6094, 75.1398, 2027)
    print("Panchang:", data["panchang"]["tithi"], "|", data["panchang"]["yoga"], "|", data["panchang"]["karana"])
    print("Chalit shifts:", {p: v["label"] for p, v in data["chalit"].items() if v["shifted"]})
    print("Planetary states:", {p: v["summary"] for p, v in data["states"].items()})
    print("Active Yogas/Doshas:", [(y[0], y[2]) for y in data["yogas_doshas"] if "Absent" not in y[2] and "Not Needed" not in y[2]])
    print("Karakamsa:", data["karakamsa"], "| AK:", data["jaimini_karakas"][0]["planet"], "| DK:", data["jaimini_karakas"][-1]["planet"])
    print("Jan 2027 Sade Sati:", data["planner"][0]["sade_sati_str"])
    print("Jan 2027 Double Transit:", data["planner"][0]["double_transit_str"])
