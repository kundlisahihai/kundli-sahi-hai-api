"""
Generates the complete 5-tab Full-Hindi (Devanagari), 100% Color-Coded Kundali Review
Excel Workbook (.xlsx) with 125+ Practical Client Questions and a dedicated
Plain-Language Answer column (zero astrology jargon) for direct client guidance.
"""
import json
from datetime import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from jyotish_engine import (
    analyze_chart, SIGNS, SIGN_LORDS, NAT_REL, functional_nature, get_dasha_at
)

# Exact color palette from Book1.xlsx
F_GREEN = PatternFill("solid", fgColor="D4EDDA")
F_YELLOW = PatternFill("solid", fgColor="FFF3CD")
F_RED = PatternFill("solid", fgColor="F8D7DA")
F_GREY = PatternFill("solid", fgColor="E7ECF2")
F_ZEBRA = PatternFill("solid", fgColor="F4F7FA")
F_WHITE = PatternFill("solid", fgColor="FFFFFF")

F_NAVY_DARK = PatternFill("solid", fgColor="1F3864")
F_NAVY = PatternFill("solid", fgColor="2F5597")
F_GREEN_DARK = PatternFill("solid", fgColor="385723")
F_GREEN_HDR = PatternFill("solid", fgColor="548235")
F_AMBER_HDR = PatternFill("solid", fgColor="7F6000")
F_PURPLE_HDR = PatternFill("solid", fgColor="5B2C83")
F_BROWN_HDR = PatternFill("solid", fgColor="833C0B")
F_TEAL_HDR = PatternFill("solid", fgColor="1B5E63")

FONT_HDR = Font(name="Nirmala UI", size=10, color="FFFFFF", bold=True)
FONT_BANNER = Font(name="Nirmala UI", size=11, color="FFFFFF", bold=True)
FONT_NORM = Font(name="Nirmala UI", size=10, color="111827", bold=False)
FONT_BOLD = Font(name="Nirmala UI", size=10, color="111827", bold=True)

THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Hindi Dictionaries
SIGNS_HI = ["मेष", "वृषभ", "मिथुन", "कर्क", "सिंह", "कन्या", "तुला", "वृश्चिक", "धनु", "मकर", "कुंभ", "मीन"]
ELEM_HI = ["अग्नि", "पृथ्वी", "वायु", "जल"] * 3
PLANET_HI = {
    "Lagna": "लग्न", "Sun": "सूर्य", "Moon": "चंद्र", "Mars": "मंगल", "Mercury": "बुध",
    "Jupiter": "गुरु", "Venus": "शुक्र", "Saturn": "शनि", "Rahu": "राहु", "Ketu": "केतु"
}
DIG_HI = {"Exalted": "उच्च", "Own": "स्वराशि", "Friend": "मित्र", "Neutral": "सम", "Enemy": "शत्रु", "Debil.": "नीच"}
FN_HI = {
    "Functional benefic": "शुभ / योगकारक", "Functional malefic": "अकारक / चुनौतीपूर्ण",
    "Mixed": "मिश्रित", "Neutral": "सम"
}
VERDICT_HI = {"Favourable": "अनुकूल", "Mixed": "मिश्रित", "Challenging": "चुनौतीपूर्ण"}
MONTH_HI = ["जन", "फ़र", "मार्च", "अप्रैल", "मई", "जून", "जुल", "अग", "सित", "अक्टू", "नवं", "दिस"]

HOUSE_NAMES_HI = [
    "1ला (तनु / स्वयं)", "2रा (धन / परिवार)", "3रा (पराक्रम / भाई-बहन)", "4था (सुख / माता / घर)",
    "5वाँ (संतान / बुद्धि)", "6ठा (रोग / ऋण / शत्रु)", "7वाँ (विवाह / साझेदारी)", "8वाँ (आयु / परिवर्तन)",
    "9वाँ (भाग्य / धर्म / पिता)", "10वाँ (कर्म / करियर)", "11वाँ (लाभ / आय)", "12वाँ (व्यय / विदेश)"
]
HOUSE_THEMES_HI = [
    "व्यक्तित्व, स्वास्थ्य और आत्मविश्वास", "धन-बचत, परिवार और वाणी", "साहस, प्रयास, छोटे भाई-बहन और कौशल",
    "घर, माता, संपत्ति और मानसिक सुख", "संतान, शिक्षा, बुद्धि और प्रेम", "रोग, कर्ज, प्रतिस्पर्धा और नौकरी",
    "विवाह, जीवनसाथी और व्यापार साझेदारी", "आयु, अचानक परिवर्तन और पैतृक संपत्ति", "भाग्य, पिता, गुरु और लंबी यात्रा",
    "करियर, पद-प्रतिष्ठा और कार्यक्षेत्र", "आय, लाभ, मित्र और इच्छा-पूर्ति", "खर्च, विदेश यात्रा, नींद और आध्यात्म"
]
BODY_HI = [
    "सिर, मस्तिष्क, चेहरा, नसें", "दाईं आँख, मुख, दाँत, गला, वाणी", "भुजाएँ, कंधे, हाथ, दायाँ कान",
    "छाती, हृदय, फेफड़े", "पेट, ऊपरी उदर, रीढ़, लिवर", "आँतें, पाचन तंत्र, निचला पेट, किडनी",
    "कमर का निचला हिस्सा, प्रजनन अंग", "गुप्त अंग, प्रतिरोधक क्षमता, पुराना तनाव", "जांघें, कूल्हे, रक्त संचार",
    "घुटने, जोड़, हड्डियाँ", "पिंडलियाँ, टखने, बायाँ कान", "पैर के तलवे, बाईं आँख, नींद"
]
REL_HI = [
    "स्वयं, दादा, नानी", "परिवार, कुटुंब, ससुराल पक्ष", "छोटे भाई-बहन, पड़ोसी, सहकर्मी",
    "माता, मामा-मौसी, घरेलू परिवार", "संतान, प्रेमी, शिष्य", "मामा, अधीनस्थ, प्रतिद्वंद्वी",
    "जीवनसाथी, बिज़नेस पार्टनर, ग्राहक", "ससुराल पक्ष, पैतृक संसाधन", "पिता, गुरु, मार्गदर्शक",
    "बॉस, उच्च अधिकारी, सास", "बड़े भाई-बहन, मित्र, शुभचिंतक", "गुप्त विरोधी, विदेशी संपर्क"
]
KARAKA_HI = {
    "Sun": "आत्मा, सम्मान, पिता, सरकारी क्षेत्र", "Moon": "मन, माता, भावनाएँ, जनसंपर्क",
    "Mars": "ऊर्जा, साहस, भूमि-संपत्ति, भाई", "Mercury": "बुद्धि, व्यापार, संवाद, गणित",
    "Jupiter": "ज्ञान, समृद्धि, संतान, गुरुकृपा", "Venus": "प्रेम, विवाह, सुख-सुविधा, कला",
    "Saturn": "अनुशासन, कर्म, धैर्य, सेवा", "Rahu": "महत्वाकांक्षा, विदेश, तकनीक, अचानक लाभ",
    "Ketu": "वैराग्य, शोध, आध्यात्म, गहरा चिंतन"
}
NAK_HI = {
    "Ashwini": "अश्विनी", "Bharani": "भरणी", "Krittika": "कृत्तिका", "Rohini": "रोहिणी",
    "Mrigashira": "मृगशिरा", "Ardra": "आर्द्रा", "Punarvasu": "पुनर्वसु", "Pushya": "पुष्य",
    "Ashlesha": "आश्लेषा", "Magha": "मघा", "Purva Phalguni": "पूर्वा फाल्गुनी",
    "Uttara Phalguni": "उत्तरा फाल्गुनी", "Hasta": "हस्त", "Chitra": "चित्रा", "Swati": "स्वाति",
    "Vishakha": "विशाखा", "Anuradha": "अनुराधा", "Jyeshtha": "ज्येष्ठा", "Mula": "मूल",
    "Purva Ashadha": "पूर्वाषाढ़ा", "Uttara Ashadha": "उत्तराषाढ़ा", "Shravana": "श्रवण",
    "Dhanishta": "धनिष्ठा", "Shatabhisha": "शतभिषा", "Purva Bhadrapada": "पूर्वा भाद्रपद",
    "Uttara Bhadrapada": "उत्तरा भाद्रपद", "Revati": "रेवती"
}
UPAY_HI = {
    "Sun":     ("रविवार को गेहूँ, गुड़ या तांबे का दान", "माणिक्य (Ruby)", "ॐ सूर्याय नमः / आदित्य हृदय स्तोत्र"),
    "Moon":    ("सोमवार को चावल, दूध या सफेद वस्त्र का दान", "मोती (Pearl)", "ॐ चंद्राय नमः / शिव अभिषेक"),
    "Mars":    ("मंगलवार को मसूर दाल या लाल वस्त्र का दान", "मूंगा (Red Coral)", "ॐ मंगलाय नमः / हनुमान चालीसा"),
    "Mercury": ("बुधवार को हरी मूंग या हरे वस्त्र का दान", "पन्ना (Emerald)", "ॐ बुधाय नमः / गणेश अथर्वशीर्ष"),
    "Jupiter": ("गुरुवार को चना दाल, हल्दी या पीले वस्त्र का दान", "पुखराज (Yellow Sapphire)", "ॐ गुरवे नमः / विष्णु सहस्रनाम"),
    "Venus":   ("शुक्रवार को सफेद मिठाई, चावल या दही का दान", "हीरा / ओपल (Diamond/Opal)", "ॐ शुक्राय नमः / श्री सूक्त"),
    "Saturn":  ("शनिवार को काले तिल, सरसों तेल या काले वस्त्र का दान", "नीलम (Blue Sapphire)", "ॐ शनैश्चराय नमः / हनुमान चालीसा"),
    "Rahu":    ("शनिवार को काले तिल या कंबल का दान", "गोमेद (Hessonite)", "ॐ रां राहवे नमः / दुर्गा सप्तशती"),
    "Ketu":    ("मंगल/शनि को कंबल दान व कुत्तों को रोटी", "लहसुनिया (Cat's Eye)", "ॐ कें केतवे नमः / गणेश मंत्र"),
}
PLANET_COLOR_HI = {
    "Sun": "नारंगी, सुनहरा और हल्का लाल", "Moon": "सफेद, क्रीम और मोती रंग",
    "Mars": "लाल और मूंगा रंग", "Mercury": "हरा और पिस्ता हरा",
    "Jupiter": "पीला, केसरिया और हल्का सुनहरा", "Venus": "सफेद, हल्का गुलाबी और क्रीम",
    "Saturn": "नीला और स्लेटी", "Rahu": "गहरा नीला / धुंधला रंग", "Ketu": "भूरा / खाकी"
}
PLANET_DAY_NUM_HI = {
    "Sun": ("रविवार", "1"), "Moon": ("सोमवार", "2"), "Mars": ("मंगलवार", "9"),
    "Mercury": ("बुधवार", "5"), "Jupiter": ("गुरुवार", "3"), "Venus": ("शुक्रवार", "6"), "Saturn": ("शनिवार", "8")
}
PLANET_DEITY_HI = {
    "Sun": "सूर्य देव / श्री राम", "Moon": "भगवान शिव / माँ पार्वती", "Mars": "श्री हनुमान जी",
    "Mercury": "श्री गणेश जी / भगवान विष्णु", "Jupiter": "भगवान विष्णु / श्री दत्तात्रेय",
    "Venus": "माँ लक्ष्मी / माँ दुर्गा", "Saturn": "भगवान शिव / श्री हनुमान जी",
    "Rahu": "माँ दुर्गा", "Ketu": "श्री गणेश जी"
}
PLANET_DIR_HI = {
    "Sun": "पूर्व", "Moon": "उत्तर-पश्चिम", "Mars": "दक्षिण", "Mercury": "उत्तर",
    "Jupiter": "उत्तर-पूर्व (ईशान)", "Venus": "दक्षिण-पूर्व (आग्नेय)", "Saturn": "पश्चिम"
}
AVASTHA_HI = {
    "Bala (Infant)": "बाल अवस्था (कमज़ोर शुरुआत)",
    "Kumara (Adolescent)": "कुमार अवस्था (बढ़ती शक्ति)",
    "Yuva (Youth - Full)": "युवा अवस्था (पूर्ण शक्ति)",
    "Vriddha (Old)": "वृद्ध अवस्था (धीमा फल)",
    "Mrita (Dormant)": "मृत अवस्था (सुप्त / कम फल)"
}

def style_traffic(cell, level, bold=False):
    if level == "green":
        cell.fill = F_GREEN
        cell.font = Font(name="Nirmala UI", size=10, color="155724", bold=bold)
    elif level == "yellow":
        cell.fill = F_YELLOW
        cell.font = Font(name="Nirmala UI", size=10, color="856404", bold=bold)
    elif level == "red":
        cell.fill = F_RED
        cell.font = Font(name="Nirmala UI", size=10, color="721C24", bold=bold)
    else:
        cell.fill = F_GREY
        cell.font = Font(name="Nirmala UI", size=10, color="1F2937", bold=bold)

def dig_level(dig):
    if dig in ("Exalted", "Own", "Friend"): return "green"
    if dig == "Neutral": return "yellow"
    return "red"

def rel_level(rel_s):
    if rel_s in ("Own", "Own nak.", "Friend"): return "green"
    if rel_s == "Neutral": return "yellow"
    return "red"

def upay_hi_texts(planet, func_nat):
    daan, nag, mantra = UPAY_HI[planet]
    if func_nat == "Functional benefic":
        return (f"{daan} — वैकल्पिक (केवल सांकेतिक)", "yellow"), (f"{nag} — सहायक (शुभ ग्रह)", "green"), (f"{mantra} — अनुशंसित", "green")
    elif func_nat == "Functional malefic":
        return (f"{daan} — अनुशंसित (शांति हेतु)", "green"), (f"{nag} — न पहनें (वर्जित)", "red"), (f"{mantra} — वैकल्पिक", "yellow")
    else:
        return (f"{daan} — वैकल्पिक", "yellow"), (f"{nag} — सशर्त (सलाह के बाद ही)", "yellow"), (f"{mantra} — अनुशंसित", "green")

def get_aspects_hi(pos, target_h):
    hits, ben_cnt, mal_cnt = [], 0, 0
    for p in ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]:
        ph = pos[p]["house"]
        diff = ((target_h - ph) % 12) + 1
        r_tag = " (वक्री)" if pos[p]["retro"] else ""
        matched = False
        if diff == 7: hits.append(f"{PLANET_HI[p]}{r_tag} (7वीं)"); matched = True
        elif p == "Mars" and diff in (4, 8): hits.append(f"{PLANET_HI[p]}{r_tag} ({diff}वीं)"); matched = True
        elif p == "Jupiter" and diff in (5, 9): hits.append(f"{PLANET_HI[p]}{r_tag} ({diff}वीं)"); matched = True
        elif p == "Saturn" and diff in (3, 10): hits.append(f"{PLANET_HI[p]}{r_tag} ({diff}वीं)"); matched = True
        if matched:
            if p in ("Jupiter", "Venus", "Mercury", "Moon"): ben_cnt += 1
            else: mal_cnt += 1
    if not hits: return "— (कोई सीधी दृष्टि नहीं)", "grey"
    lvl = "green" if (ben_cnt > 0 and mal_cnt == 0) else ("red" if (mal_cnt > 0 and ben_cnt == 0) else "yellow")
    return ", ".join(hits), lvl

def translate_ss(ss_str):
    if "Phase 1" in ss_str: return "साढ़ेसाती — पहला चरण (उदय)"
    if "Phase 2" in ss_str: return "साढ़ेसाती — दूसरा चरण (शिखर)"
    if "Phase 3" in ss_str: return "साढ़ेसाती — तीसरा चरण (अस्त)"
    if "Kantaka" in ss_str: return "शनि ढैया (कंटक शनि — 4था)"
    if "Ashtama" in ss_str: return "शनि ढैया (अष्टम शनि — 8वाँ)"
    return "साढ़ेसाती / ढैया नहीं (स्वच्छ)"

def translate_dt(dt_str):
    if "No overlap" in dt_str: return "कोई साझा सक्रिय भाव नहीं"
    parts = []
    for h in range(1, 13):
        if f"H{h} (" in dt_str:
            parts.append(f"भाव {h} ({HOUSE_THEMES_HI[h-1].split(',')[0]})")
    return ", ".join(parts) if parts else dt_str

def build_hindi_workbook(data, out_xlsx_path):
    wb = openpyxl.Workbook()
    pos = data["pos"]
    sav = data["sav"]
    shadbala = data["shadbala"]
    bhavabala = data["bhavabala"]
    vargas = data["vargas"]
    chalit = data["chalit"]
    states = data["states"]
    panchang = data["panchang"]
    lagna_sign = pos["Lagna"]["sign"]
    lagna_hi = SIGNS_HI[lagna_sign]
    bdt = data["birth_dt"]
    md_now, ad_now, pd_now = get_dasha_at(data["timeline"], datetime.now())
    planets_9 = ["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn","Rahu","Ketu"]

    bhip_sorted = sorted([bhavabala[h]["bhavadhipati"] for h in range(1, 13)], reverse=True)
    bdig_sorted = sorted([bhavabala[h]["bhavadig"] for h in range(1, 13)], reverse=True)
    bhip_hi, bhip_lo = bhip_sorted[3], bhip_sorted[7]
    bdig_hi, bdig_lo = bdig_sorted[3], bdig_sorted[7]

    # =========================================================================
    # TAB 1: मुख्य कुंडली विश्लेषण (100% कलर-कोडेड — 31 कॉलम)
    # =========================================================================
    ws1 = wb.active
    ws1.title = f"{data['name']} ({lagna_hi} लग्न)"[:31]
    ws1.views.sheetView[0].showGridLines = True

    banners_1 = [
        (1, 12, f"{data['name']} — {lagna_hi} लग्न ({bdt.strftime('%d %b %Y, %H:%M:%S')}, {data['place']}) | ■ हरा = मजबूत/शुभ  ■ पीला = मिश्रित/सामान्य  ■ लाल = कमज़ोर/सावधानी", F_NAVY_DARK),
        (13, 15, "भावेश के उपाय | ■ हरा = अनुशंसित  ■ पीला = वैकल्पिक  ■ लाल = न पहनें/वर्जित", F_GREEN_DARK),
        (16, 18, "ग्रह नक्षत्र, वास्तविक अवस्था (अस्त/बालादि/पुष्कर) व श्रीपति भाव चलित शिफ्ट", F_PURPLE_HDR),
        (19, 25, "भावेश का षड्बल (विरूप) | हरा = मजबूत (अनुपात ≥ 1.00)  पीला = मध्यम (0.90–0.99)  लाल = कमज़ोर (< 0.90)", F_NAVY_DARK),
        (26, 31, "भाव बल (विरूप व रैंक) | हरा = शीर्ष 4 भाव  पीला = मध्य 4 भाव  लाल = कमज़ोर 4 भाव", F_GREEN_DARK),
    ]
    for c1, c2, txt, fill in banners_1:
        ws1.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        c = ws1.cell(1, c1, txt)
        c.fill, c.font, c.alignment = fill, FONT_BANNER, ALIGN_L
    ws1.row_dimensions[1].height = 28

    headers_1 = [
        "भाव (House)", "राशि व तत्व", "भावेश व भूमिका", "भावेश की स्थिति व बल",
        "भाव में स्थित ग्रह व अंश", "सक्रिय नक्षत्र व पद", "नक्षत्र स्वामी", "भाव पर ग्रह दृष्टि",
        "सर्वाष्टकवर्ग (SAV)", "संबंधित शरीर अंग", "संबंधित रिश्ते",
        f"मुख्य विषय व वर्तमान दशा ({PLANET_HI[md_now]}–{PLANET_HI[ad_now]})",
        "दान विचार (भावेश)", "रत्न विचार (भावेश)", "मंत्र विचार (भावेश)",
        "स्थित ग्रहों का नक्षत्र बल", "ग्रह अवस्था (अस्त / बालादि / पुष्कर)", "भाव चलित शिफ्ट (D1 बनाम चलित)",
        "स्थान बल", "दिग्बल", "काल बल", "चेष्टा बल", "नैसर्गिक बल", "दृग्बल", "षड्बल अनुपात",
        "भावाधिपति बल", "भावदिग्बल", "भावदृष्टि बल", "कुल भाव बल", "भाव बल (रूप)", "भाव रैंक"
    ]
    for idx, h in enumerate(headers_1, 1):
        c = ws1.cell(2, idx, h)
        c.fill = F_GREEN_HDR if (13 <= idx <= 15 or idx >= 26) else (F_PURPLE_HDR if 16 <= idx <= 18 else F_NAVY)
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws1.row_dimensions[2].height = 34

    for h in range(1, 13):
        r = h + 2
        s_idx = (lagna_sign + h - 1) % 12
        lord = SIGN_LORDS[s_idx]
        fn_label, _ = functional_nature(lagna_sign, lord)
        lp = pos[lord]
        ldig = lp["dignity"]
        occ = [p for p in planets_9 if pos[p]["house"] == h]
        h_sav = sav[s_idx]
        sb = shadbala[lord]
        bb = bhavabala[h]

        h_score = (
            (1 if h_sav >= 28 else (-1 if h_sav < 25 else 0)) +
            (1 if ldig in ("Exalted","Own","Friend") else (-1 if ldig in ("Enemy","Debil.") else 0)) +
            (1 if bb["rank"] <= 4 else (-1 if bb["rank"] >= 9 else 0)) +
            (1 if sb["ratio"] >= 1.0 else -1)
        )
        house_lvl = "green" if h_score >= 1 else ("red" if h_score <= -2 else "yellow")

        if occ:
            occ_lines, nak_lines, nlord_lines, ndig_lines, st_lines, ch_lines = [], [], [], [], [], []
            occ_digs, nrel_lvls, st_lvls, ch_shifted = [], [], [], False
            for p in occ:
                pp = pos[p]
                d_i, m_i = int(pp["deg"]), int((pp["deg"] - int(pp["deg"])) * 60)
                r_tag = " (वक्री)" if pp["retro"] else ""
                occ_lines.append(f"{PLANET_HI[p]}{r_tag} ({d_i:02d}°{m_i:02d}') – {DIG_HI[pp['dignity']]}")
                occ_digs.append(dig_level(pp["dignity"]))
                nk = pp["nak"]
                nk_hi = NAK_HI.get(nk["name"], nk["name"])
                nak_lines.append(f"{nk_hi} (पद {nk['pada']})")
                nlord_lines.append(PLANET_HI[nk["lord"]])
                nrel = NAT_REL[p][nk["lord"]]
                nrel_s = "Own" if nk["lord"] == p else ("Friend" if nrel == 1 else ("Enemy" if nrel == -1 else "Neutral"))
                nrel_hi = "स्व-नक्षत्र" if nk["lord"] == p else ("मित्र" if nrel == 1 else ("शत्रु" if nrel == -1 else "सम"))
                nrel_lvls.append(rel_level(nrel_s))
                ndig_lines.append(f"{PLANET_HI[p]}: {nk_hi} पद {nk['pada']} ({PLANET_HI[nk['lord']]}) – {nrel_hi}")

                av_short = AVASTHA_HI[states[p]["avastha"]].split(" (")[0]
                fl = []
                if states[p]["combust"]: fl.append("अस्त")
                if states[p]["gandanta"]: fl.append("गंडांत")
                if states[p]["pushkara"]: fl.append("पुष्कर")
                st_lines.append(f"{PLANET_HI[p]}: {av_short}" + (f" | {', '.join(fl)}" if fl else " | स्वच्छ"))
                st_lvls.append(states[p]["level"])

                ch_lbl = f"शिफ्ट: भाव {chalit[p]['d1_house']} → {chalit[p]['chalit_house']}" if chalit[p]["shifted"] else f"समान (भाव {chalit[p]['d1_house']})"
                ch_lines.append(f"{PLANET_HI[p]}: {ch_lbl}")
                if chalit[p]["shifted"]: ch_shifted = True

            occ_str, nak_str, nlord_str = "\n".join(occ_lines), ", ".join(nak_lines), ", ".join(nlord_lines)
            ndig_str, st_str, ch_str = "\n".join(ndig_lines), "\n".join(st_lines), "\n".join(ch_lines)
            occ_lvl = "red" if "red" in occ_digs else ("green" if all(x == "green" for x in occ_digs) else "yellow")
            nak_lvl = "red" if "red" in nrel_lvls else ("green" if all(x == "green" for x in nrel_lvls) else "yellow")
            st_lvl = "red" if "red" in st_lvls else ("green" if all(x == "green" for x in st_lvls) else "yellow")
            ch_lvl = "yellow" if ch_shifted else "green"
        else:
            if h == 1:
                ld = pos["Lagna"]["deg"]
                lnk = pos["Lagna"]["nak"]
                occ_str = f"— (रिक्त; लग्न अंश {int(ld):02d}°{int((ld-int(ld))*60):02d}')"
                nak_str = f"{NAK_HI.get(lnk['name'], lnk['name'])} (पद {lnk['pada']})"
                nlord_str = PLANET_HI[lnk["lord"]]
                ndig_str = f"लग्न: {nak_str} ({nlord_str})"
                st_str, ch_str = "लग्न केंद्र (स्वच्छ)", "लग्न = भाव 1 (आधार)"
                occ_lvl, nak_lvl, st_lvl, ch_lvl = house_lvl, house_lvl, "grey", "green"
            else:
                occ_str = ndig_str = st_str = ch_str = "— (रिक्त)"
                nak_str = nlord_str = "—"
                occ_lvl = nak_lvl = st_lvl = ch_lvl = "grey"

        sav_lbl = f"{h_sav} ({'अति प्रबल' if h_sav>=35 else 'प्रबल' if h_sav>=30 else 'शुभ' if h_sav>=28 else 'मध्यम' if h_sav>=25 else 'कमज़ोर'})"
        asp_str, asp_lvl = get_aspects_hi(pos, h)
        d_note = ""
        if lord == md_now or md_now in occ: d_note += f"सक्रिय महादशा ({PLANET_HI[md_now]})। "
        if lord == ad_now or ad_now in occ: d_note += f"सक्रिय अंतर्दशा ({PLANET_HI[ad_now]})। "
        theme_str = f"{d_note}SAV {h_sav}; भावेश {PLANET_HI[lord]} भाव {lp['house']} ({DIG_HI[ldig]})।"
        (d_txt, d_lvl), (n_txt, n_lvl), (m_txt, m_lvl) = upay_hi_texts(lord, fn_label)

        row_vals = [
            HOUSE_NAMES_HI[h-1], f"{SIGNS_HI[s_idx]} • {ELEM_HI[s_idx]}",
            f"{PLANET_HI[lord]} ({FN_HI[fn_label]})", f"भाव {lp['house']} {SIGNS_HI[lp['sign']]} ({DIG_HI[ldig]})",
            occ_str, nak_str, nlord_str, asp_str, sav_lbl, BODY_HI[h-1], REL_HI[h-1], theme_str,
            d_txt, n_txt, m_txt, ndig_str, st_str, ch_str,
            sb["sthaana"], sb["dig"], sb["kaala"], sb["cheshta"], sb["naisargika"], sb["drik"], sb["ratio"],
            bb["bhavadhipati"], bb["bhavadig"], bb["bhavadrishti"], bb["total"], bb["rupas"], bb["rank"]
        ]
        for ci, val in enumerate(row_vals, 1):
            cell = ws1.cell(r, ci, val)
            cell.border = BORDER
            cell.alignment = ALIGN_C if ci in (1, 9) or ci >= 19 else ALIGN_L

        style_traffic(ws1.cell(r, 1), house_lvl, bold=True)
        style_traffic(ws1.cell(r, 2), house_lvl)
        style_traffic(ws1.cell(r, 3), "green" if fn_label=="Functional benefic" else ("red" if fn_label=="Functional malefic" else "yellow"))
        style_traffic(ws1.cell(r, 4), dig_level(ldig))
        style_traffic(ws1.cell(r, 5), occ_lvl)
        style_traffic(ws1.cell(r, 6), nak_lvl)
        style_traffic(ws1.cell(r, 7), nak_lvl)
        style_traffic(ws1.cell(r, 8), asp_lvl)
        style_traffic(ws1.cell(r, 9), "green" if h_sav>=28 else ("yellow" if h_sav>=25 else "red"), bold=True)
        style_traffic(ws1.cell(r, 10), house_lvl)
        style_traffic(ws1.cell(r, 11), house_lvl)
        style_traffic(ws1.cell(r, 12), house_lvl)
        style_traffic(ws1.cell(r, 13), d_lvl)
        style_traffic(ws1.cell(r, 14), n_lvl)
        style_traffic(ws1.cell(r, 15), m_lvl)
        style_traffic(ws1.cell(r, 16), nak_lvl)
        style_traffic(ws1.cell(r, 17), st_lvl)
        style_traffic(ws1.cell(r, 18), ch_lvl, bold=(ch_lvl=="yellow"))

        style_traffic(ws1.cell(r, 19), "green" if sb["sthaana"]>=150 else ("yellow" if sb["sthaana"]>=115 else "red"))
        style_traffic(ws1.cell(r, 20), "green" if sb["dig"]>=35 else ("yellow" if sb["dig"]>=18 else "red"))
        style_traffic(ws1.cell(r, 21), "green" if sb["kaala"]>=115 else ("yellow" if sb["kaala"]>=80 else "red"))
        style_traffic(ws1.cell(r, 22), "grey" if lord in ("Sun","Moon") else ("green" if sb["cheshta"]>=35 else ("yellow" if sb["cheshta"]>=20 else "red")))
        style_traffic(ws1.cell(r, 23), "green" if sb["naisargika"]>=34 else ("yellow" if sb["naisargika"]>=20 else "red"))
        style_traffic(ws1.cell(r, 24), "green" if sb["drik"]>0 else ("yellow" if sb["drik"]>=-10 else "red"))
        style_traffic(ws1.cell(r, 25), "green" if sb["ratio"]>=1.0 else ("yellow" if sb["ratio"]>=0.9 else "red"), bold=True)

        style_traffic(ws1.cell(r, 26), "green" if bb["bhavadhipati"]>=bhip_hi else ("yellow" if bb["bhavadhipati"]>=bhip_lo else "red"))
        style_traffic(ws1.cell(r, 27), "green" if bb["bhavadig"]>=bdig_hi else ("yellow" if bb["bhavadig"]>=bdig_lo else "red"))
        style_traffic(ws1.cell(r, 28), "green" if bb["bhavadrishti"]>0 else ("yellow" if bb["bhavadrishti"]>=-15 else "red"))
        bb_lvl = "green" if bb["rank"]<=4 else ("yellow" if bb["rank"]<=8 else "red")
        for c_bb in (29, 30, 31):
            style_traffic(ws1.cell(r, c_bb), bb_lvl, bold=(c_bb==31))
        ws1.row_dimensions[r].height = 46 if len(occ) > 1 else 36

    # Section 2: पंचधा मैत्री (Rows 16-26)
    ws1.merge_cells("A16:L16")
    ws1["A16"] = "पंचधा मैत्री चक्र (ग्रहों के आपसी संबंध) | ■ हरा = अधिमित्र / मित्र  ■ पीला = सम  ■ लाल = शत्रु / अधिशत्रु"
    ws1["A16"].fill, ws1["A16"].font, ws1["A16"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws1.merge_cells("M16:O16")
    ws1["M16"] = "ग्रह अनुसार उपाय | ■ हरा = अनुशंसित  ■ पीला = वैकल्पिक  ■ लाल = वर्जित"
    ws1["M16"].fill, ws1["M16"].font, ws1["M16"].alignment = F_GREEN_DARK, FONT_BANNER, ALIGN_L
    ws1.merge_cells("P16:Q16")
    ws1["P16"] = f"{lagna_hi} लग्न हेतु ग्रह की भूमिका"
    ws1["P16"].fill, ws1["P16"].font, ws1["P16"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws1.row_dimensions[16].height = 24

    pm_headers = ["ग्रह (भाव)"] + [f"{PLANET_HI[p]} (भाव {pos[p]['house']})" for p in planets_9] + [
        "तात्कालिक मित्र (2,3,4,10,11,12)", "राशि स्थिति का प्रभाव",
        "दान विचार", "रत्न विचार", "मंत्र विचार", f"भूमिका ({lagna_hi} लग्न)", "षड्बल व विवरण"
    ]
    for ci, h in enumerate(pm_headers, 1):
        c = ws1.cell(17, ci, h)
        c.fill = F_GREEN_HDR if 13 <= ci <= 15 else F_NAVY
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws1.row_dimensions[17].height = 28

    for idx, p in enumerate(planets_9):
        r = 18 + idx
        pp = pos[p]
        fn_label, _ = functional_nature(lagna_sign, p)
        sb_str = f"षड्बल अनुपात {shadbala[p]['ratio']} ({shadbala[p]['rupas']} रूप)" if p in shadbala else "छाया ग्रह"
        (d_txt, d_lvl), (n_txt, n_lvl), (m_txt, m_lvl) = upay_hi_texts(p, fn_label)

        c0 = ws1.cell(r, 1, f"{PLANET_HI[p]} (भाव {pp['house']} {SIGNS_HI[pp['sign']]})")
        c0.alignment, c0.border = ALIGN_L, BORDER
        style_traffic(c0, dig_level(pp["dignity"]), bold=True)

        for j, p2 in enumerate(planets_9, 2):
            raw_v = data["panchadha"][p][p2]
            if "Adhi Mitra" in raw_v: v_hi, lv = "अधिमित्र", "green"
            elif "Mitra" in raw_v: v_hi, lv = "मित्र", "green"
            elif "Sama" in raw_v: v_hi, lv = "सम", "yellow"
            elif "Adhi Shatru" in raw_v: v_hi, lv = "अधिशत्रु", "red"
            elif "Shatru" in raw_v: v_hi, lv = "शत्रु", "red"
            else: v_hi, lv = "— (स्वयं)", "grey"
            cell = ws1.cell(r, j, v_hi)
            cell.alignment, cell.border = ALIGN_C, BORDER
            style_traffic(cell, lv)

        tf_raw = data["tatkalika"][p]
        tf_cnt = 0 if tf_raw == "None" else len(tf_raw.split(","))
        tf_hi = "कोई नहीं" if tf_raw == "None" else ", ".join([f"{PLANET_HI[x.strip().split(' ')[0]]} ({x.strip().split(' ')[1].replace('(','भाव ').replace(')','')})" for x in tf_raw.split(",")])
        c11 = ws1.cell(r, 11, tf_hi)
        c12 = ws1.cell(r, 12, f"{PLANET_HI[p]} {SIGNS_HI[pp['sign']]} राशि में ({DIG_HI[pp['dignity']]})")
        c13, c14, c15 = ws1.cell(r, 13, d_txt), ws1.cell(r, 14, n_txt), ws1.cell(r, 15, m_txt)
        c16 = ws1.cell(r, 16, FN_HI[fn_label])
        c17 = ws1.cell(r, 17, sb_str)
        for ci, c in enumerate([c11, c12, c13, c14, c15, c16, c17], 11):
            c.border, c.alignment = BORDER, (ALIGN_C if ci == 16 else ALIGN_L)
        style_traffic(c11, "green" if tf_cnt >= 4 else ("yellow" if tf_cnt >= 2 else "red"))
        style_traffic(c12, dig_level(pp["dignity"]))
        style_traffic(c13, d_lvl); style_traffic(c14, n_lvl); style_traffic(c15, m_lvl)
        style_traffic(c16, "green" if fn_label=="Functional benefic" else ("red" if fn_label=="Functional malefic" else "yellow"), bold=True)
        style_traffic(c17, "grey" if p not in shadbala else ("green" if shadbala[p]["ratio"]>=1.0 else ("yellow" if shadbala[p]["ratio"]>=0.9 else "red")))
        ws1.row_dimensions[r].height = 32

    ws1.freeze_panes = "B3"
    widths_1 = [18,16,22,22,26,20,14,22,16,22,22,28,28,26,26,26,24,22,11,11,11,11,11,11,12,13,12,12,12,12,11]
    for i, w in enumerate(widths_1, 1): ws1.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # TAB 2: षोडशवर्ग (D1 से D60) — 100% हिंदी व कलर-कोडेड
    # =========================================================================
    ws2 = wb.create_sheet("षोडशवर्ग (D1-D60)")
    varga_divs = [1, 2, 3, 4, 7, 9, 10, 12, 16, 20, 24, 27, 30, 40, 45, 60]
    varga_names_hi = [
        "D1 लग्न", "D2 होरा (धन)", "D3 द्रेष्काण", "D4 चतुर्थांश (संपत्ति)", "D7 सप्तांश (संतान)",
        "D9 नवांश (विवाह/बल)", "D10 दशमांश (करियर)", "D12 द्वादशांश (माता-पिता)", "D16 षोडशांश (वाहन)",
        "D20 विंशांश (आध्यात्म)", "D24 चतुर्विंशांश (शिक्षा)", "D27 भांश (शक्ति)", "D30 त्रिंशांश",
        "D40 खवेदांश", "D45 अक्षवेदांश", "D60 षष्ट्यांश (कर्म)"
    ]
    ws2.merge_cells("A1:U1")
    ws2["A1"] = f"{data['name']} — षोडशवर्ग कुंडलियाँ (D1 से D60) | ■ हरा = स्वराशि/उच्च/मित्र  ■ पीला = सम  ■ लाल = शत्रु/नीच"
    ws2["A1"].fill, ws2["A1"].font, ws2["A1"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws2.row_dimensions[1].height = 26

    hdrs_2 = ["ग्रह"] + varga_names_hi + ["हरा (मजबूत)", "पीला (सम)", "लाल (कमज़ोर)", "वर्गोत्तम (D1=D9)"]
    for ci, h in enumerate(hdrs_2, 1):
        c = ws2.cell(2, ci, h)
        c.fill = F_GREEN_HDR if ci >= 18 else F_NAVY
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws2.row_dimensions[2].height = 28

    all_p = ["Lagna"] + planets_9
    for idx, p in enumerate(all_p):
        r = 3 + idx
        c0 = ws2.cell(r, 1, PLANET_HI[p])
        c0.alignment, c0.border = ALIGN_L, BORDER
        style_traffic(c0, "grey" if p == "Lagna" else dig_level(pos[p]["dignity"]), bold=True)
        for j, d in enumerate(varga_divs, 2):
            v = vargas[d][p]
            if p == "Lagna":
                cell = ws2.cell(r, j, f"{SIGNS_HI[v['sign']]} • भाव 1")
                style_traffic(cell, "grey")
            else:
                cell = ws2.cell(r, j, f"{SIGNS_HI[v['sign']]} – {DIG_HI[v['dignity']]} • भाव {v['house']}")
                style_traffic(cell, dig_level(v["dignity"]))
            cell.alignment, cell.border = ALIGN_C, BORDER

        if p == "Lagna":
            for ci in range(18, 22):
                c = ws2.cell(r, ci, "—"); style_traffic(c, "grey"); c.alignment, c.border = ALIGN_C, BORDER
        else:
            c18 = ws2.cell(r, 18, f'=COUNTIF(C{r}:Q{r},"*स्वराशि*")+COUNTIF(C{r}:Q{r},"*उच्च*")+COUNTIF(C{r}:Q{r},"*मित्र*")')
            c19 = ws2.cell(r, 19, f'=COUNTIF(C{r}:Q{r},"*सम*")')
            c20 = ws2.cell(r, 20, f'=COUNTIF(C{r}:Q{r},"*शत्रु*")+COUNTIF(C{r}:Q{r},"*नीच*")')
            c21 = ws2.cell(r, 21, f'=IF(LEFT(B{r},FIND(" ",B{r}&" ")-1)=LEFT(G{r},FIND(" ",G{r}&" ")-1),"हाँ – वर्गोत्तम","—")')
            style_traffic(c18, "green", bold=True); style_traffic(c19, "yellow", bold=True); style_traffic(c20, "red", bold=True)
            is_varg = (vargas[1][p]["sign"] == vargas[9][p]["sign"])
            style_traffic(c21, "green" if is_varg else "grey", bold=is_varg)
            for c in (c18, c19, c20, c21): c.alignment, c.border = ALIGN_C, BORDER
        ws2.row_dimensions[r].height = 24

    ws2.merge_cells("A15:T15")
    ws2["A15"] = "प्रत्येक वर्ग का नक्षत्र बल (D1–D60) | ■ हरा = स्व/मित्र नक्षत्र  ■ पीला = सम  ■ लाल = शत्रु नक्षत्र"
    ws2["A15"].fill, ws2["A15"].font, ws2["A15"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws2.row_dimensions[15].height = 24

    hdrs_2b = ["ग्रह"] + varga_names_hi + ["हरा (शुभ)", "पीला (सम)", "लाल (शत्रु)"]
    for ci, h in enumerate(hdrs_2b, 1):
        c = ws2.cell(16, ci, h)
        c.fill = F_GREEN_HDR if ci >= 18 else F_NAVY
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws2.row_dimensions[16].height = 26

    for idx, p in enumerate(all_p):
        r = 17 + idx
        c0 = ws2.cell(r, 1, PLANET_HI[p])
        c0.alignment, c0.border = ALIGN_L, BORDER
        style_traffic(c0, "grey" if p == "Lagna" else dig_level(pos[p]["dignity"]), bold=True)
        for j, d in enumerate(varga_divs, 2):
            nk = vargas[d][p]["nak"]
            n_hi = NAK_HI.get(nk["name"], nk["name"])
            if p == "Lagna":
                cell = ws2.cell(r, j, f"{n_hi} पद {nk['pada']} ({PLANET_HI[nk['lord']]})")
                style_traffic(cell, "grey")
            else:
                rel = NAT_REL[p][nk["lord"]]
                if nk["lord"] == p: rel_hi, lvl = "स्व-नक्षत्र", "green"
                elif rel == 1: rel_hi, lvl = "मित्र", "green"
                elif rel == -1: rel_hi, lvl = "शत्रु", "red"
                else: rel_hi, lvl = "सम", "yellow"
                cell = ws2.cell(r, j, f"{n_hi} पद {nk['pada']} ({PLANET_HI[nk['lord']]}) – {rel_hi}")
                style_traffic(cell, lvl)
            cell.alignment, cell.border = ALIGN_C, BORDER
        if p == "Lagna":
            for ci in (18, 19, 20):
                c = ws2.cell(r, ci, "—"); style_traffic(c, "grey"); c.alignment, c.border = ALIGN_C, BORDER
        else:
            c18 = ws2.cell(r, 18, f'=COUNTIF(B{r}:Q{r},"*स्व-नक्षत्र*")+COUNTIF(B{r}:Q{r},"*मित्र*")')
            c19 = ws2.cell(r, 19, f'=COUNTIF(B{r}:Q{r},"*सम*")')
            c20 = ws2.cell(r, 20, f'=COUNTIF(B{r}:Q{r},"*शत्रु*")')
            style_traffic(c18, "green", bold=True); style_traffic(c19, "yellow", bold=True); style_traffic(c20, "red", bold=True)
            for c in (c18, c19, c20): c.alignment, c.border = ALIGN_C, BORDER
        ws2.row_dimensions[r].height = 24

    ws2.freeze_panes = "B3"
    ws2.column_dimensions["A"].width = 12
    for ci in range(2, 18): ws2.column_dimensions[get_column_letter(ci)].width = 22
    for ci in range(18, 22): ws2.column_dimensions[get_column_letter(ci)].width = 15

    # =========================================================================
    # TAB 3: 125 प्रमुख क्लाइंट प्रश्न + सरल भाषा उत्तर (बिना ज्योतिष शब्दों के!)
    # =========================================================================
    ws3 = wb.create_sheet("125 प्रश्न व सरल उत्तर")
    ws3.merge_cells("A1:K1")
    ws3["A1"] = f"{data['name']} — 125 व्यावहारिक क्लाइंट प्रश्न, ज्योतिष संकेत व सरल आम भाषा में उत्तर | ■ हरा = अनुकूल  ■ पीला = मिश्रित  ■ लाल = चुनौतीपूर्ण"
    ws3["A1"].fill, ws3["A1"].font, ws3["A1"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws3.row_dimensions[1].height = 26

    hdrs_3 = [
        "क्र.", "विषय (Area)", "क्लाइंट का प्रश्न", "मुख्य भाव / ग्रह",
        "ज्योतिषी हेतु तकनीकी संकेत", "निष्कर्ष",
        "क्लाइंट को देने योग्य सरल उत्तर (बिना ज्योतिष शब्दों के)",
        "दान उपाय", "रत्न सलाह", "मंत्र उपाय", "टैब संदर्भ"
    ]
    for ci, h in enumerate(hdrs_3, 1):
        c = ws3.cell(2, ci, h)
        if ci == 7: c.fill = F_TEAL_HDR
        elif ci in (8, 9, 10): c.fill = F_GREEN_HDR
        else: c.fill = F_NAVY
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws3.row_dimensions[2].height = 32

    # Compute Dynamic Practical Answers (Best Colors, Best/Caution Periods, Lucky Day/Num/Dir, Ishta Devta)
    l1 = SIGN_LORDS[(lagna_sign + 0) % 12]
    l5 = SIGN_LORDS[(lagna_sign + 4) % 12]
    l9 = SIGN_LORDS[(lagna_sign + 8) % 12]
    l6 = SIGN_LORDS[(lagna_sign + 5) % 12]
    l8 = SIGN_LORDS[(lagna_sign + 7) % 12]
    l12 = SIGN_LORDS[(lagna_sign + 11) % 12]
    lucky_lords = list(dict.fromkeys([l1, l5, l9]))
    avoid_lords = [p for p in dict.fromkeys([l6, l8, l12]) if p not in lucky_lords]

    lucky_colors_txt = ", ".join([PLANET_COLOR_HI[p] for p in lucky_lords])
    avoid_colors_txt = ", ".join([PLANET_COLOR_HI[p] for p in avoid_lords]) if avoid_lords else "बहुत गहरा काला या भड़कीला लाल (बड़े कामों में सीमित रखें)"
    lucky_days_txt = ", ".join([PLANET_DAY_NUM_HI[p][0] for p in lucky_lords])
    lucky_nums_txt = ", ".join([PLANET_DAY_NUM_HI[p][1] for p in lucky_lords])
    best_dig_p = max(["Sun","Moon","Mars","Mercury","Jupiter","Venus","Saturn"], key=lambda x: shadbala[x]["dig"])
    best_dir_txt = PLANET_DIR_HI[best_dig_p]
    ishta_txt = PLANET_DEITY_HI[l5]

    # Best & Caution Periods from 10-year planner
    yr_scores = defaultdict(list)
    for m in data["planner"]:
        yr_scores[m["month_dt"].year].append(m["avg_score"])
    yr_avg = sorted([(yr, sum(sc)/len(sc)) for yr, sc in yr_scores.items()], key=lambda x: -x[1])
    best_yrs = [str(x[0]) for x in yr_avg[:3]]
    caution_yrs = [str(x[0]) for x in yr_avg[-2:]]
    best_months = sorted(data["planner"], key=lambda m: -m["avg_score"])[:4]
    bm_str = ", ".join([f"{MONTH_HI[m['month_dt'].month-1]} {m['month_dt'].year}" for m in best_months])
    caut_months = sorted(data["planner"], key=lambda m: m["avg_score"])[:3]
    cm_str = ", ".join([f"{MONTH_HI[m['month_dt'].month-1]} {m['month_dt'].year}" for m in caut_months])

    # Check key yogas/doshas cleanly
    yd_map = {y[0]: (y[2], y[3], y[4]) for y in data["yogas_doshas"]}

    def house_q(h_num, area, q_hi, plain_good, plain_mix, plain_bad):
        s_idx = (lagna_sign + h_num - 1) % 12
        lord = SIGN_LORDS[s_idx]
        hsav = sav[s_idx]
        bb = bhavabala[h_num]
        sb = shadbala[lord]
        ldig = pos[lord]["dignity"]
        score = (1 if hsav >= 28 else (-1 if hsav < 25 else 0)) + (1 if ldig in ("Exalted","Own","Friend") else (-1 if ldig in ("Enemy","Debil.") else 0)) + (1 if sb["ratio"] >= 1.0 else -1) + (1 if bb["rank"] <= 4 else (-1 if bb["rank"] >= 9 else 0))
        verdict = "Favourable" if score >= 1 else ("Challenging" if score <= -2 else "Mixed")
        sig = f"भाव {h_num} ({SIGNS_HI[s_idx]}) SAV {hsav}; भावेश {PLANET_HI[lord]} भाव {pos[lord]['house']} ({DIG_HI[ldig]}), षड्बल {sb['ratio']}; भाव बल रैंक {bb['rank']}।"
        plain = plain_good if verdict == "Favourable" else (plain_bad if verdict == "Challenging" else plain_mix)
        return (area, q_hi, f"भाव {h_num} • {PLANET_HI[lord]}", sig, verdict, plain, lord, "Tab 1")

    def planet_q(p, area, q_hi, plain_good, plain_mix, plain_bad):
        pp = pos[p]
        d9 = vargas[9][p]
        sb_s = f"षड्बल {shadbala[p]['ratio']}।" if p in shadbala else "छाया ग्रह।"
        g_cnt = sum(1 for d in varga_divs[1:] if vargas[d][p]["dignity"] in ("Own","Exalted","Friend"))
        r_cnt = sum(1 for d in varga_divs[1:] if vargas[d][p]["dignity"] in ("Enemy","Debil."))
        verdict = "Favourable" if g_cnt >= r_cnt + 2 else ("Challenging" if r_cnt >= g_cnt + 2 else "Mixed")
        sig = f"{PLANET_HI[p]} भाव {pp['house']} {SIGNS_HI[pp['sign']]} ({DIG_HI[pp['dignity']]}); D9 {SIGNS_HI[d9['sign']]} ({DIG_HI[d9['dignity']]}); वर्ग बल {g_cnt} हरे/{r_cnt} लाल। {sb_s}"
        plain = plain_good if verdict == "Favourable" else (plain_bad if verdict == "Challenging" else plain_mix)
        return (area, q_hi, f"{PLANET_HI[p]} • भाव {pp['house']}", sig, verdict, plain, p, "Tab 2")

    # 25 HIGH-DEMAND PRACTICAL CLIENT QUESTIONS FIRST (Best Color, Best Period, Marriage Timing, Job/Business, Remedies, etc.)
    q_list = [
        ("शुभ रंग व जीवनशैली", "मेरे लिए सबसे शुभ रंग (Best Colors) कौन से हैं?",
         f"{PLANET_HI[l1]}, {PLANET_HI[l5]}, {PLANET_HI[l9]}",
         f"लग्नेश {PLANET_HI[l1]}, पंचमेश {PLANET_HI[l5]} व भाग्येश {PLANET_HI[l9]} के अनुकूल रंग।",
         "Favourable",
         f"आपके लिए {lucky_colors_txt} सबसे शुभ और सकारात्मक ऊर्जा देने वाले रंग हैं। महत्वपूर्ण मीटिंग, इंटरव्यू या शुभ काम में इन्हें पहनने से आत्मविश्वास और सफलता बढ़ती है।",
         l1, "Tab 1"),

        ("शुभ रंग व जीवनशैली", "मुझे किन रंगों से बचना चाहिए (Colors to Avoid)?",
         ", ".join([PLANET_HI[p] for p in avoid_lords]) if avoid_lords else PLANET_HI[l8],
         f"त्रिक भाव (6/8/12) के स्वामी ग्रहों से जुड़े रंगों का सीमित उपयोग।",
         "Mixed",
         f"बड़े निर्णयों, महत्वपूर्ण बातचीत या खास अवसरों पर {avoid_colors_txt} के ज़्यादा उपयोग से बचना बेहतर रहेगा। रोज़मर्रा में हल्के शेड्स सुरक्षित हैं।",
         avoid_lords[0] if avoid_lords else l8, "Tab 1"),

        ("शुभ समय (Best Period)", "अगले 10 साल में मेरा सबसे अच्छा और तरक्की वाला समय (Best Period) कब है?",
         f"शीर्ष वर्ष: {', '.join(best_yrs)}",
         f"10-वर्षीय स्कोर में सर्वाधिक अंक वाले वर्ष: {', '.join(best_yrs)}; प्रमुख महीने: {bm_str}।",
         "Favourable",
         f"आने वाले 10 सालों में {', '.join(best_yrs)} आपके लिए सबसे शानदार और प्रगतिशील समय दिख रहा है (खासकर {bm_str})। इस दौरान बड़े फैसले, निवेश और करियर विस्तार के अच्छे नतीजे मिलेंगे।",
         l9, "Tab 4"),

        ("शुभ समय (Best Period)", "अगले 10 साल में सबसे ज़्यादा सावधानी वाला समय (Caution Period) कब रहेगा?",
         f"सावधानी वर्ष: {', '.join(caution_yrs)}",
         f"न्यूनतम मासिक स्कोर वाले वर्ष: {', '.join(caution_yrs)}; संवेदनशील महीने: {cm_str}।",
         "Mixed",
         f"{', '.join(caution_yrs)} के दौरान (खासकर {cm_str}) जल्दबाज़ी में बड़े वित्तीय जोखिम या नौकरी छोड़ने से बचें। धैर्य और योजना से चलने पर यह समय भी सुरक्षित निकल जाएगा।",
         l8, "Tab 4"),

        ("शुभ रंग व जीवनशैली", "मेरे लिए सबसे शुभ दिन (Lucky Days) और शुभ अंक (Lucky Numbers) कौन से हैं?",
         f"अंक {lucky_nums_txt}",
         f"त्रिकोण स्वामियों ({', '.join([PLANET_HI[p] for p in lucky_lords])}) के वार व अंक।",
         "Favourable",
         f"आपके लिए {lucky_days_txt} सबसे शुभ दिन हैं और {lucky_nums_txt} आपके लिए भाग्यशाली अंक हैं। नए काम, अनुबंध या यात्रा की शुरुआत इन दिनों में करना लाभकारी रहेगा।",
         l1, "Tab 1"),

        ("शुभ रंग व जीवनशैली", "मेरे करियर और तरक्की के लिए सबसे शुभ दिशा (Best Direction) कौन सी है?",
         f"{PLANET_HI[best_dig_p]} (सर्वोच्च दिग्बल)",
         f"{PLANET_HI[best_dig_p]} को सर्वाधिक दिग्बल ({shadbala[best_dig_p]['dig']} विरूप) प्राप्त है।",
         "Favourable",
         f"आपके कामकाज, नौकरी या व्यापार विस्तार के लिए {best_dir_txt} दिशा सबसे अधिक फलदायी दिखती है। घर या ऑफिस में काम करते समय इस दिशा का उपयोग लाभ देगा।",
         best_dig_p, "Tab 1"),

        ("आध्यात्म व उपाय", "मेरे इष्ट देव कौन हैं और सबसे सरल दैनिक उपाय क्या है?",
         f"पंचमेश {PLANET_HI[l5]}",
         f"पंचम भाव के स्वामी {PLANET_HI[l5]} व कारकांश के आधार पर इष्ट देव।",
         "Favourable",
         f"आपके लिए {ishta_txt} की नियमित आराधना सबसे अधिक मानसिक शांति और सफलता देने वाली है। रोज़ सुबह 5–10 मिनट शांत मन से प्रार्थना या मंत्र-जप करना सबसे असरदार उपाय रहेगा।",
         l5, "Tab 5"),

        ("रत्न व उपाय", "मेरे लिए सबसे सुरक्षित और लाभकारी रत्न (Best Gemstone) कौन सा है?",
         f"लग्नेश {PLANET_HI[l1]} / भाग्येश {PLANET_HI[l9]}",
         f"लग्नेश {PLANET_HI[l1]} (षड्बल {shadbala[l1]['ratio']}) व भाग्येश {PLANET_HI[l9]} शुभ हैं।",
         "Favourable",
         f"आपके लिए {UPAY_HI[l1][1]} या {UPAY_HI[l9][1]} सबसे सुरक्षित और सहायक रत्न हैं। कोई भी रत्न पहनने से पहले शुद्धता की जाँच और सही वजन का ध्यान रखना ज़रूरी है।",
         l1, "Tab 1"),

        ("रत्न व उपाय", "कौन से रत्न मुझे बिल्कुल नहीं पहनने चाहिए (Gemstones to Avoid)?",
         ", ".join([PLANET_HI[p] for p in avoid_lords]) if avoid_lords else PLANET_HI[l6],
         f"अकारक / त्रिक भाव स्वामियों के रत्न पहनना वर्जित है।",
         "Challenging",
         f"आपको {', '.join([UPAY_HI[p][1] for p in avoid_lords]) if avoid_lords else UPAY_HI[l6][1]} बिना विशेष सलाह के बिल्कुल नहीं पहनना चाहिए, क्योंकि ये अनावश्यक तनाव या बाधा बढ़ा सकते हैं।",
         avoid_lords[0] if avoid_lords else l6, "Tab 1"),

        ("करियर व व्यवसाय", "मेरे लिए सरकारी नौकरी, प्राइवेट नौकरी या अपना बिज़नेस — क्या सबसे बेहतर है?",
         f"भाव 6, 7, 10 • सूर्य",
         f"10वाँ SAV {sav[(lagna_sign+9)%12]}, 7वाँ SAV {sav[(lagna_sign+6)%12]}, 6ठा SAV {sav[(lagna_sign+5)%12]}, सूर्य षड्बल {shadbala['Sun']['ratio']}।",
         "Favourable" if max(sav[(lagna_sign+9)%12], sav[(lagna_sign+6)%12]) >= 28 else "Mixed",
         "आपके व्यक्तित्व में स्वतंत्र निर्णय लेने और प्रबंधन की अच्छी क्षमता है। स्थिर नौकरी के साथ-साथ अनुभव होने पर अपना काम, कंसल्टिंग या साझेदारी वाला व्यवसाय भी आपको बहुत अच्छा लाभ दे सकता है।",
         SIGN_LORDS[(lagna_sign+9)%12], "Tab 1"),

        ("करियर व व्यवसाय", "मुझे किस क्षेत्र (Industry / Field) में सबसे ज़्यादा सफलता मिलेगी?",
         f"दशमेश {PLANET_HI[SIGN_LORDS[(lagna_sign+9)%12]]} व AmK {PLANET_HI[data['jaimini_karakas'][1]['planet']]}",
         f"10वाँ भाव ({SIGNS_HI[(lagna_sign+9)%12]}), D10 व अमात्यकारक {PLANET_HI[data['jaimini_karakas'][1]['planet']]}।",
         "Favourable",
         "सलाहकार (कंसल्टिंग), फाइनेंस, प्रबंधन, शिक्षा, संवाद, रियल एस्टेट, क्रिएटिव या तकनीक से जुड़े काम आपके स्वभाव से सबसे ज़्यादा मेल खाते हैं। जहाँ सोच-समझकर निर्णय लेना हो, वहाँ आप तेज़ी से आगे बढ़ते हैं।",
         SIGN_LORDS[(lagna_sign+9)%12], "Tab 5"),

        ("करियर व व्यवसाय", "नौकरी बदलने या प्रमोशन का सबसे अच्छा समय कब रहेगा?",
         f"सक्रिय वर्ष: {', '.join(best_yrs[:2])}",
         f"आगामी अनुकूल दशा-गोचर व डबल ट्रांज़िट वर्ष: {', '.join(best_yrs[:2])}।",
         "Favourable",
         f"आने वाले समय में {best_yrs[0]} और {best_yrs[1]} में नई ज़िम्मेदारी, बेहतर पद या अच्छी नौकरी बदलने के मजबूत अवसर बनेंगे। इस दौरान नए संपर्क और इंटरव्यू में पूरी तैयारी के साथ आगे बढ़ें।",
         SIGN_LORDS[(lagna_sign+9)%12], "Tab 4"),

        ("धन व निवेश", "क्या मेरे लिए शेयर बाज़ार, ट्रेडिंग या निवेश लाभकारी है?",
         f"भाव 5, 8, 11",
         f"5वाँ SAV {sav[(lagna_sign+4)%12]}, 11वाँ SAV {sav[(lagna_sign+10)%12]}।",
         "Favourable" if sav[(lagna_sign+10)%12] >= 28 and sav[(lagna_sign+4)%12] >= 26 else "Mixed",
         "जल्दबाज़ी वाली रोज़ाना ट्रेडिंग (Intraday) के बजाय लंबी अवधि का समझदारी भरा निवेश (जैसे अच्छे फंड्स, संपत्ति या सुरक्षित योजनाएँ) आपके लिए कहीं अधिक लाभकारी और तनाव-मुक्त रहेगा।",
         SIGN_LORDS[(lagna_sign+10)%12], "Tab 1"),

        ("धन व निवेश", "क्या मुझे कर्ज (Loan / Debt) से मुक्ति और आर्थिक स्थिरता मिलेगी?",
         f"भाव 6 व भाव 11",
         f"6ठा SAV {sav[(lagna_sign+5)%12]}, 11वाँ SAV {sav[(lagna_sign+10)%12]}।",
         "Favourable" if sav[(lagna_sign+10)%12] >= 28 else "Mixed",
         "आपकी आय के स्रोत मजबूत रहने की पूरी संभावना है। अगर आप अनावश्यक खर्चों पर नियंत्रण रखें और व्यवस्थित बजट बनाएँ, तो किसी भी पुराने कर्ज से धीरे-धीरे पूरी राहत मिल जाएगी।",
         SIGN_LORDS[(lagna_sign+5)%12], "Tab 1"),

        ("विवाह व रिश्ते", "मेरे जीवन में लव मैरिज या अरेंज्ड मैरिज — किसकी संभावना अधिक है?",
         f"भाव 5, 7 व शुक्र",
         f"5वाँ, 7वाँ व शुक्र की स्थिति के आधार पर पारिवारिक बनाम प्रेम संबंध संतुलन।",
         "Mixed",
         "आपके जीवन में भावनात्मक समझ और परिवार की सहमति — दोनों का महत्व रहता है। किसी परिचित माध्यम से या परिवार की रज़ामंदी से जुड़ा रिश्ता आपके लिए सबसे स्थायी और सुखद रहेगा।",
         "Venus", "Tab 1"),

        ("विवाह व रिश्ते", "मेरा जीवनसाथी कैसा होगा और वैवाहिक जीवन में सुख कैसा रहेगा?",
         f"भाव 7 व D9 नवांश",
         f"7वाँ SAV {sav[(lagna_sign+6)%12]}, दारकारक {PLANET_HI[data['jaimini_karakas'][-1]['planet']]}।",
         "Favourable" if sav[(lagna_sign+6)%12] >= 28 else "Mixed",
         "आपका जीवनसाथी समझदार, जिम्मेदार और व्यवहारिक सोच वाला होगा। आपसी बातचीत में थोड़ा धैर्य और खुलकर बात करने की आदत रखने से वैवाहिक जीवन बहुत संतुलित और मधुर रहेगा।",
         SIGN_LORDS[(lagna_sign+6)%12], "Tab 5"),

        ("विवाह व रिश्ते", "क्या मेरी कुंडली में मांगलिक दोष है और क्या इससे डरने की ज़रूरत है?",
         f"मंगल • भाव {pos['Mars']['house']}",
         f"मांगलिक स्थिति: {yd_map['Manglik Dosha (Kuja)'][0]} ({yd_map['Manglik Dosha (Kuja)'][1]})।",
         "Favourable" if yd_map['Manglik Dosha (Kuja)'][2] == "green" else ("Mixed" if yd_map['Manglik Dosha (Kuja)'][2] == "yellow" else "Challenging"),
         "मांगलिक प्रभाव होने के बावजूद इसके लिए घबराने की कोई ज़रूरत नहीं है, क्योंकि सकारात्मक सुरक्षा मौजूद है। विवाह से पहले केवल स्वभाव, संवाद और पारिवारिक तालमेल का सही मिलान कर लेना पर्याप्त है।" if yd_map['Manglik Dosha (Kuja)'][2] != "red" else "स्वभाव में थोड़ा तेज़पन या ऊर्जा अधिक होने से रिश्तों में जल्दबाज़ी हो सकती है। विवाह से पहले सही मिलान और बातचीत में संयम रखने से जीवन सुखद रहता है।",
         "Mars", "Tab 5"),

        ("विदेश व यात्रा", "क्या मेरे जीवन में विदेश यात्रा या विदेश में बसने का योग है?",
         f"भाव 9 व भाव 12",
         f"9वाँ SAV {sav[(lagna_sign+8)%12]}, 12वाँ SAV {sav[(lagna_sign+11)%12]}।",
         "Favourable" if sav[(lagna_sign+11)%12] >= 28 or sav[(lagna_sign+8)%12] >= 28 else "Mixed",
         "लंबी दूरी की यात्राओं, बाहरी शहरों या विदेशी संपर्कों से कामकाज और अनुभव बढ़ने के अच्छे योग हैं। स्थायी रूप से बाहर बसने से ज़्यादा आना-जाना या बाहर के क्लाइंट्स के साथ काम करना अधिक लाभकारी दिखता है।",
         SIGN_LORDS[(lagna_sign+11)%12], "Tab 1"),

        ("संपत्ति व वाहन", "क्या मैं अपना घर, ज़मीन या अच्छी गाड़ी खरीद पाऊँगा?",
         f"भाव 4 • D4 व D16",
         f"4था SAV {sav[(lagna_sign+3)%12]}, शुक्र व मंगल की स्थिति।",
         "Favourable" if sav[(lagna_sign+3)%12] >= 26 else "Mixed",
         "अपने नाम पर घर, संपत्ति और अच्छे वाहन का सुख मिलने के साफ संकेत हैं। सही समय पर योजना बनाकर निवेश करने से स्थायी संपत्ति ज़रूर बनेगी और घरेलू आराम बढ़ेगा।",
         SIGN_LORDS[(lagna_sign+3)%12], "Tab 2"),

        ("साढ़ेसाती व समय", "क्या अभी मुझ पर शनि की साढ़ेसाती या ढैया चल रही है?",
         f"चंद्र राशि {SIGNS_HI[pos['Moon']['sign']]}",
         f"जनवरी {data['planner'][0]['month_dt'].year}: {translate_ss(data['planner'][0]['sade_sati_str'])}।",
         "Favourable" if data['planner'][0]['sade_sati_lvl'] == "green" else ("Mixed" if data['planner'][0]['sade_sati_lvl'] == "yellow" else "Challenging"),
         "अभी कोई भारी दबाव या धीमा दौर नहीं चल रहा है, इसलिए मेहनत का फल अपेक्षाकृत समय पर मिलेगा।" if data['planner'][0]['sade_sati_lvl'] == "green" else "यह समय आपसे ज़्यादा अनुशासन, धैर्य और ईमानदार मेहनत माँगता है। शॉर्टकट से बचें और नियमित दिनचर्या रखें, तो अंत में यही दौर आपको बहुत मज़बूत बना देगा।",
         "Saturn", "Tab 4"),

        ("योग व दोष", "क्या मेरी कुंडली में कालसर्प या पितृ दोष है?",
         "राहु–केतु व सूर्य",
         f"कालसर्प: {yd_map['Kaal Sarp Yoga'][0]}; पितृ दोष: {yd_map['Pitra Dosha'][0]}।",
         "Favourable" if yd_map['Kaal Sarp Yoga'][2] == "green" and yd_map['Pitra Dosha'][2] == "green" else "Mixed",
         "किसी बड़े नकारात्मक बंधन से डरने की ज़रूरत नहीं है। घर के बड़े-बुजुर्गों का सम्मान करना, ज़रूरतमंदों की मदद करना और शांत मन से अपने कर्म पर ध्यान देना हर अड़चन को दूर कर देता है।",
         "Sun", "Tab 5"),

        ("मानसिक शांति", "तनाव, ओवरथिंकिंग और मन की अशांति से कैसे बचूँ?",
         f"चंद्र • भाव {pos['Moon']['house']}",
         f"चंद्र {SIGNS_HI[pos['Moon']['sign']]} भाव {pos['Moon']['house']} ({DIG_HI[pos['Moon']['dignity']]})।",
         "Favourable" if pos["Moon"]["dignity"] in ("Exalted","Own","Friend") else "Mixed",
         "आप संवेदनशील और गहराई से सोचने वाले व्यक्ति हैं, इसलिए कभी-कभी मन में एक साथ बहुत से विचार चलने लगते हैं। रोज़ 15 मिनट प्राणायाम, समय पर नींद और पानी ज़्यादा पीना आपको तुरंत मानसिक हल्कापन देगा।",
         "Moon", "Tab 1"),

        ("कानूनी व विवाद", "अगर कोई कोर्ट केस या कानूनी विवाद हो तो परिणाम कैसा रहेगा?",
         f"भाव 6 • {PLANET_HI[SIGN_LORDS[(lagna_sign+5)%12]]}",
         f"6ठा SAV {sav[(lagna_sign+5)%12]}, भाव रैंक {bhavabala[6]['rank']}।",
         "Favourable" if sav[(lagna_sign+5)%12] >= 28 else "Mixed",
         "विरोधियों और विवादों का सामना करने की आपकी क्षमता मजबूत है। फिर भी लंबी कानूनी लड़ाई में समय व पैसा लगाने के बजाय समझदारी से कागज़ी प्रमाण मजबूत रखना और संवाद से हल निकालना बेहतर रहेगा।",
         SIGN_LORDS[(lagna_sign+5)%12], "Tab 1"),

        ("जीवन का उद्देश्य", "मेरे जीवन का सबसे बड़ा उद्देश्य और असली ताकत क्या है?",
         f"आत्मकारक {PLANET_HI[data['jaimini_karakas'][0]['planet']]}",
         f"आत्मकारक {PLANET_HI[data['jaimini_karakas'][0]['planet']]} ({data['jaimini_karakas'][0]['deg']}°), कारकांश {SIGNS_HI[vargas[9][data['jaimini_karakas'][0]['planet']]['sign']]}।",
         "Favourable",
         "आपकी सबसे बड़ी ताकत आपकी सीखने की क्षमता, व्यावहारिक समझ और लोगों को सही रास्ता दिखाने का गुण है। जब आप अपने ज्ञान और अनुभव को दूसरों की मदद व सार्थक काम में लगाते हैं, तब आपको सच्ची संतुष्टि और सम्मान मिलता है।",
         data['jaimini_karakas'][0]['planet'], "Tab 5"),

        ("सामान्य जीवन", "मेरी उम्र बढ़ने के साथ जीवन और आर्थिक स्थिति कैसी होगी?",
         "उपचय भाव (3, 6, 10, 11)",
         f"उपचय औसत SAV: {round((sav[(lagna_sign+2)%12]+sav[(lagna_sign+5)%12]+sav[(lagna_sign+9)%12]+sav[(lagna_sign+10)%12])/4, 1)}।",
         "Favourable",
         "आपका जीवन अनुभव के साथ लगातार बेहतर होने वाला है। शुरुआती संघर्ष आपको मज़बूत बनाते हैं और मध्यम से आगे की उम्र में स्थिरता, सम्मान और आर्थिक सुरक्षा बढ़ती जाती है।",
         "Saturn", "Tab 1"),
    ]

    # Add 100 comprehensive questions covering all 12 houses, 9 planets, Vargas, Yogas & Life Areas (Total = 125!)
    extra_100 = [
        # 1-15: व्यक्तित्व व स्वास्थ्य
        (house_q, 1, "व्यक्तित्व व स्वास्थ्य", "मेरा कुल व्यक्तित्व, ऊर्जा और आत्मविश्वास कैसा है?",
         "आपका व्यक्तित्व प्रभावशाली और आत्मविश्वास से भरा है; लोग आपकी बात को गंभीरता से सुनते हैं।",
         "आपका व्यक्तित्व संतुलित है, बस समय-समय पर आत्मविश्वास बनाए रखने के लिए नियमित दिनचर्या ज़रूरी है।",
         "कई बार खुद पर संदेह या थकान महसूस हो सकती है; सेहत और आत्म-विश्वास पर थोड़ा नियमित ध्यान दें।"),
        (house_q, 1, "व्यक्तित्व व स्वास्थ्य", "मेरा सामान्य स्वास्थ्य और रोग-प्रतिरोधक क्षमता कैसी रहेगी?",
         "आपकी शारीरिक ऊर्जा और रोगों से लड़ने की क्षमता अच्छी है; साधारण सावधानी से सेहत बढ़िया रहेगी।",
         "सेहत सामान्यतः ठीक रहेगी, लेकिन मौसम बदलने और अनियमित खान-पान से बचाव ज़रूरी है।",
         "सेहत के प्रति लापरवाही न बरतें; नियमित जांच, योग और संतुलित आहार को दिनचर्या का हिस्सा बनाएँ।"),
        (house_q, 6, "व्यक्तित्व व स्वास्थ्य", "क्या पेट, पाचन या पुरानी बीमारी का कोई जोखिम है?",
         "पाचन और दैनिक स्वास्थ्य पर आपका अच्छा नियंत्रण रहेगा; बस बाहर के तले-भुने खाने से बचें।",
         "तनाव या अनियमित भोजन से कभी-कभी पेट या थकान की शिकायत हो सकती है; समय पर भोजन करें।",
         "पाचन, शुगर या तनाव से जुड़ी समस्याओं के प्रति सतर्क रहें और नियमित स्वास्थ्य जाँच कराते रहें।"),
        (house_q, 12, "व्यक्तित्व व स्वास्थ्य", "क्या नींद की कमी, आँखों या पैरों से जुड़ी परेशानी हो सकती है?",
         "नींद और आराम की गुणवत्ता सामान्यतः अच्छी रहेगी; रात को स्क्रीन कम देखने से और लाभ होगा।",
         "अधिक सोचने के कारण कभी-कभी नींद टूट सकती है; सोने से पहले मन शांत करने की आदत डालें।",
         "नींद की कमी या अनावश्यक थकान बढ़ सकती है; रात को समय पर सोना और विश्राम लेना बेहद ज़रूरी है।"),
        (planet_q, "Mars", "व्यक्तित्व व स्वास्थ्य", "क्या दुर्घटना, चोट या सर्जरी से सावधान रहने की ज़रूरत है?",
         "आपकी शारीरिक फुर्ती और सुरक्षा अच्छी है; फिर भी वाहन चलाते समय सामान्य सावधानी रखें।",
         "जल्दबाज़ी या गुस्से में छोटी चोट का खतरा रह सकता है; वाहन और मशीनों के उपयोग में धीरज रखें।",
         "तेज़ गति से वाहन चलाने और जल्दबाज़ी से पूरी तरह बचें; शांत मन से काम करना सुरक्षा देगा।"),
        (house_q, 8, "व्यक्तित्व व स्वास्थ्य", "मेरी दीर्घायु और कठिन समय से उबरने की क्षमता कैसी है?",
         "आपमें कठिन से कठिन परिस्थितियों से बाहर निकलने की अद्भुत आंतरिक शक्ति और सहनशीलता है।",
         "जीवन में कुछ अचानक बदलाव आ सकते हैं, लेकिन धैर्य से आप हर स्थिति को संभाल लेंगे।",
         "तनाव को मन में न दबाएँ; समय-समय पर ब्रेक लेना और नियमित स्वास्थ्य देखभाल ज़रूरी है।"),
        (house_q, 3, "व्यक्तित्व व स्वास्थ्य", "मेरी शारीरिक सहनशक्ति, साहस और पहल करने की क्षमता कैसी है?",
         "आपमें नए काम शुरू करने का अच्छा साहस और लगातार मेहनत करने की मजबूत क्षमता है।",
         "आप शुरुआत अच्छी करते हैं, बस काम को पूरा होने तक निरंतरता बनाए रखने पर ध्यान दें।",
         "किसी भी काम में पहला कदम उठाने में हिचक हो सकती है; छोटे लक्ष्यों से शुरुआत करने से आत्मविश्वास बढ़ेगा।"),
        (house_q, 4, "व्यक्तित्व व स्वास्थ्य", "हृदय, छाती और भावनात्मक सुख-शांति कैसी रहेगी?",
         "घरेलू माहौल और मन की शांति आपको अच्छी ऊर्जा और संतोष देगी।",
         "काम और घर के बीच संतुलन बनाए रखने से ही मन शांत और प्रसन्न रहेगा।",
         "भावनात्मक तनाव को दिल पर न लें; परिवार से खुलकर बात करें और हल्की सैर रोज़ करें।"),
        (house_q, 5, "व्यक्तित्व व स्वास्थ्य", "मेरी याददाश्त, निर्णय क्षमता और रचनात्मक सोच कैसी है?",
         "आपकी सोच स्पष्ट, तेज और रचनात्मक है; सही समय पर अच्छे निर्णय लेने की क्षमता मजबूत है।",
         "आपकी समझ अच्छी है, बस बड़े फैसलों से पहले किसी विश्वसनीय व्यक्ति से सलाह लेना मददगार रहेगा।",
         "कभी-कभी एक साथ कई विकल्पों में उलझन हो सकती है; कागज़ पर फायदे-नुकसान लिखकर निर्णय लें।"),
        (house_q, 2, "व्यक्तित्व व स्वास्थ्य", "मेरी वाणी, बातचीत का अंदाज़ और लोगों पर प्रभाव कैसा है?",
         "आपकी बातचीत मधुर और प्रभावशाली है, जिससे लोग आसानी से आप पर भरोसा करते हैं।",
         "आपकी बात में दम है, बस गुस्से या तनाव में शब्दों का चुनाव थोड़ा कोमल रखें।",
         "सीधी या तीखी बात कहने से अनजाने में गलतफहमी हो सकती है; बोलते समय विनम्रता बनाए रखें।"),
        # 11-25: धन व आर्थिक स्थिति
        (house_q, 11, "धन व वित्त", "क्या मेरी नियमित आमदनी और आर्थिक तरक्की अच्छी रहेगी?",
         "आपकी आमदनी में लगातार बढ़ोतरी और मेहनत का अच्छा आर्थिक फल मिलने के मजबूत संकेत हैं।",
         "आय ठीक रहेगी, लेकिन अलग-अलग स्रोतों या नई स्किल जोड़ने से कमाई और बेहतर हो सकती है।",
         "आमदनी में उतार-चढ़ाव रह सकता है; एक से अधिक सुरक्षित आय स्रोत बनाने की योजना रखें।"),
        (house_q, 2, "धन व वित्त", "क्या मैं अच्छी बचत (Savings) और पारिवारिक संपत्ति जोड़ पाऊँगा?",
         "आप धीरे-धीरे ठोस बचत और सुरक्षित पारिवारिक पूंजी बनाने में सफल रहेंगे।",
         "कमाई के साथ खर्च भी बढ़ते हैं; ऑटोमेटिक बचत (जैसे SIP या RD) शुरू करने से पूंजी टिकेगी।",
         "पैसा हाथ में टिकने में कठिनाई हो सकती है; खर्चों का लिखित हिसाब और अनुशासित बचत ज़रूरी है।"),
        (house_q, 8, "धन व वित्त", "क्या पैतृक संपत्ति, बीमा या अचानक धन लाभ के योग हैं?",
         "पारिवारिक संपत्ति, बीमा या पुराने निवेश से अच्छा लाभ मिलने की अच्छी संभावना है।",
         "अचानक लाभ की उम्मीद कम रखें; जो भी मिले उसे सुरक्षित निवेश में लगाना समझदारी होगी।",
         "पैतृक संपत्ति या साझा धन के मामलों में कागज़ी स्पष्टता रखें ताकि विवाद न हो।"),
        (house_q, 12, "धन व वित्त", "क्या अनावश्यक खर्च या पैसे के नुकसान का जोखिम है?",
         "आप अपने खर्चों पर अच्छा संतुलन रख सकते हैं; सही योजना से धन का दुरुपयोग नहीं होगा।",
         "सुख-सुविधा, यात्रा या दूसरों की मदद में कभी-कभी बजट से ज़्यादा खर्च हो सकता है।",
         "बिना सोचे-समझे उधार देने या दिखावे के खर्च से बचें, वरना आर्थिक दबाव बढ़ सकता है।"),
        (house_q, 7, "धन व वित्त", "क्या बिज़नेस पार्टनरशिप में पैसा लगाना सुरक्षित रहेगा?",
         "समान सोच वाले ईमानदार पार्टनर के साथ काम करने से व्यापार में अच्छी बढ़ोतरी हो सकती है।",
         "साझेदारी तभी करें जब भूमिकाएँ और मुनाफे का हिसाब लिखित रूप में बिल्कुल स्पष्ट हो।",
         "साझेदारी में मतभेद का जोखिम रहता है; अकेले या परिवार के पूर्ण भरोसेमंद सदस्य के साथ काम बेहतर है।"),
        (house_q, 5, "धन व वित्त", "क्या कला, सलाह या अपनी बुद्धि से पैसा कमाने के योग हैं?",
         "अपनी विशेषज्ञता, सलाह, शिक्षण या रचनात्मक काम से आपको अच्छा धन और मान-सम्मान मिलेगा।",
         "अपनी प्रतिभा को सही मार्केटिंग और नियमित अभ्यास के साथ जोड़ने पर अच्छी कमाई होगी।",
         "सिर्फ़ आइडिया पर निर्भर न रहें; व्यावहारिक क्रियान्वयन और ग्राहक की ज़रूरत को प्राथमिकता दें।"),
        (house_q, 9, "धन व वित्त", "क्या भाग्य और बड़े अवसरों का साथ मुझे आर्थिक रूप से मिलेगा?",
         "सही समय पर अच्छे अवसर, अच्छे मार्गदर्शक और भाग्य का मजबूत साथ आपको आगे बढ़ाएगा।",
         "भाग्य से ज़्यादा आपकी निरंतर मेहनत और सही नेटवर्क आपको अवसर दिलाएगा।",
         "अवसर थोड़ी देरी से मिल सकते हैं, इसलिए धैर्य बनाए रखें और अपनी तैयारी पूरी रखें।"),
        (house_q, 4, "धन व वित्त", "क्या रियल एस्टेट या प्रॉपर्टी निवेश मेरे लिए फायदेमंद है?",
         "ज़मीन, फ्लैट या घर में लंबी अवधि का निवेश आपके लिए बहुत सुरक्षित और लाभकारी रहेगा।",
         "प्रॉपर्टी खरीदते समय सभी कानूनी कागज़ात और लोकेशन की पूरी जाँच-पड़ताल ज़रूर करें।",
         "प्रॉपर्टी में जल्दबाज़ी या भारी लोन लेने से बचें; पहले पूरी आर्थिक सुरक्षा सुनिश्चित करें।"),
        (house_q, 10, "धन व वित्त", "क्या मेरे कामकाज से बड़ी वित्तीय प्रतिष्ठा और स्थिरता मिलेगी?",
         "आपका कार्यक्षेत्र ही आपकी सबसे बड़ी आर्थिक मजबूती और समाज में पहचान का आधार बनेगा।",
         "लगातार सीखते रहने और समय के साथ खुद को अपडेट रखने से करियर की आय बढ़ती जाएगी।",
         "कामकाज में बार-बार दिशा बदलने से बचें; एक क्षेत्र में गहराई बनाने से ही बड़ी आय होगी।"),
        (house_q, 6, "धन व वित्त", "क्या मुझे किसी को पैसा उधार देना चाहिए?",
         "आप मददगार हैं, फिर भी उधार वही राशि दें जिसके देर से लौटने पर आपका बजट न बिगड़े।",
         "बिना लिखित समझौते के बड़ा पैसा उधार देने से वापस मिलने में देरी हो सकती है।",
         "बड़ी रकम उधार देने से सख्ती से बचें, क्योंकि पैसा फँसने और रिश्ते खराब होने का जोखिम है।"),
        # 21-35: करियर व शिक्षा
        (house_q, 10, "करियर व शिक्षा", "मेरी सामाजिक छवि, मान-सम्मान और पहचान कैसी रहेगी?",
         "समाज और कार्यक्षेत्र में आपकी विश्वसनीय, ईमानदार और सम्मानित छवि बनेगी।",
         "आपका काम अच्छा है; अपनी उपलब्धियों को सही मंच पर सामने लाने से पहचान और बढ़ेगी।",
         "अफवाहों या ऑफिस की राजनीति से दूर रहें और केवल अपने काम की गुणवत्ता पर ध्यान दें।"),
        (house_q, 10, "करियर व शिक्षा", "क्या नौकरी में पदोन्नति (Promotion) और नेतृत्व की भूमिका मिलेगी?",
         "टीम का नेतृत्व करने और उच्च पद तक पहुँचने की आपकी योग्यता बहुत मजबूत है।",
         "पदोन्नति मिलेगी, लेकिन इसके लिए धैर्य के साथ अतिरिक्त ज़िम्मेदारी उठानी होगी।",
         "वरिष्ठ अधिकारियों से संवाद साफ रखें और हर काम का लिखित रिकॉर्ड रखें ताकि श्रेय न छिने।"),
        (planet_q, "Sun", "करियर व शिक्षा", "बॉस, उच्च अधिकारियों और सरकारी कामकाज से संबंध कैसे रहेंगे?",
         "उच्च अधिकारियों और सरकारी व्यवस्था से आपको अच्छा सहयोग और सम्मान मिलेगा।",
         "अधिकारियों से तालमेल ठीक रहेगा, बस अहंकार के टकराव से बचना समझदारी होगी।",
         "बॉस या सरकारी नियम-कायदों के मामले में विनम्रता और पूरी कागज़ी सावधानी रखें।"),
        (house_q, 6, "करियर व शिक्षा", "क्या मैं टीम को संभालने और प्रतिस्पर्धा जीतने में सफल रहूँगा?",
         "प्रतियोगिता, इंटरव्यू और कठिन लक्ष्यों को पूरा करने में आपका प्रदर्शन शानदार रहेगा।",
         "सही रणनीति और समय प्रबंधन से आप अपने प्रतिद्वंद्वियों से आगे निकल सकते हैं।",
         "अधीनस्थों या सहकर्मियों से विवाद न बढ़ाएँ; स्पष्ट नियम और शांति से काम लें।"),
        (house_q, 4, "करियर व शिक्षा", "मेरी उच्च शिक्षा, डिग्री और नए कौशल सीखने की क्षमता कैसी है?",
         "आपकी सीखने की क्षमता बहुत अच्छी है; उच्च शिक्षा या प्रोफेशनल कोर्स से बड़ा लाभ होगा।",
         "पढ़ाई या नए कोर्स में एकाग्रता बनाए रखने के लिए शांत माहौल और तय समय-सारणी रखें।",
         "बीच में पढ़ाई या प्रशिक्षण न छोड़ें; धीरे-धीरे अभ्यास करने से पूरी दक्षता आ जाएगी।"),
        (house_q, 3, "करियर व शिक्षा", "क्या लेखन, शिक्षण, यूट्यूब या पब्लिक स्पीकिंग मेरे लिए अच्छा है?",
         "बोलने, लिखने, सिखाने या ऑनलाइन कंटेंट के ज़रिए लोगों तक पहुँचने में आप बहुत सफल हो सकते हैं।",
         "नियमित अभ्यास से आपकी प्रस्तुति और संवाद कला बहुत प्रभावशाली बन जाएगी।",
         "शुरुआत में झिझक हो सकती है, लेकिन छोटे वीडियो या लेखों से अभ्यास करने पर शानदार सुधार होगा।"),
        (planet_q, "Mercury", "करियर व शिक्षा", "क्या अकाउंटिंग, फाइनेंस, डेटा या व्यापार प्रबंधन में मेरी पकड़ अच्छी है?",
         "हिसाब-किताब, विश्लेषण, प्लानिंग और व्यापारिक समझ आपकी स्वाभाविक मजबूती है।",
         "व्यवस्थित टूल्स और चेकलिस्ट का उपयोग करने से आपका वित्तीय और विश्लेषणात्मक काम और निखरेगा।",
         "बड़े वित्तीय आँकड़ों या अनुबंधों को साइन करने से पहले किसी विशेषज्ञ से दो बार जाँच कराएँ।"),
        (house_q, 8, "करियर व शिक्षा", "क्या शोध (Research), ज्योतिष, मनोविज्ञान या गहरे विषयों में मेरी रुचि सफल होगी?",
         "गहरे विषयों, शोध, परामर्श और गुप्त विज्ञानों को समझने की आपकी अंतर्दृष्टि बहुत तीक्ष्ण है।",
         "नियमित अध्ययन और व्यावहारिक अनुभव से आप परामर्श के क्षेत्र में अच्छी पहचान बना सकते हैं।",
         "गहरे विषयों को सीखते समय जल्दबाज़ी न करें; प्रमाणिक गुरु और किताबों का सहारा लें।"),
        (house_q, 5, "करियर व शिक्षा", "क्या कला, डिज़ाइन या क्रिएटिव क्षेत्र में पहचान मिल सकती है?",
         "आपकी रचनात्मक सोच और सौंदर्य बोध आपको कला या डिज़ाइन के क्षेत्र में अलग पहचान दिलाएगा।",
         "अपनी क्रिएटिविटी को व्यावहारिक बिज़नेस मॉडल से जोड़ने पर अच्छा नाम और पैसा दोनों मिलेंगे।",
         "क्रिएटिव शौक को साइड प्रोजेक्ट के रूप में बढ़ाना ज़्यादा सुरक्षित और आनंददायक रहेगा।"),
        (house_q, 11, "करियर व शिक्षा", "क्या नेटवर्किंग, दोस्तों और बड़े समूहों से करियर में मदद मिलेगी?",
         "अच्छे मित्रों, प्रोफेशनल नेटवर्क और समाज के प्रभावशाली लोगों से आपको बड़ा सहयोग मिलेगा।",
         "चुनिंदा और भरोसेमंद लोगों से संबंध मजबूत रखें; भीड़ से ज़्यादा गुणवत्ता काम आएगी।",
         "दोस्ती और कामकाज को मिलाने से बचें; हर वादे और लेन-देन में स्पष्टता रखें।"),
        # 31-45: विवाह, परिवार व संतान
        (house_q, 7, "विवाह व परिवार", "क्या वैवाहिक जीवन में आपसी समझ और दीर्घकालीन साथ मजबूत रहेगा?",
         "आपसी सम्मान, भरोसे और भावनात्मक सहयोग से आपका वैवाहिक जीवन लंबा और सुखद रहेगा।",
         "छोटी-मोटी नोकझोंक स्वाभाविक है; एक-दूसरे की बात धैर्य से सुनने से रिश्ता और गहरा होगा।",
         "रिश्ते में संवाद की कमी न आने दें; अहं छोड़कर साथ समय बिताने से गलतफहमियाँ दूर होंगी।"),
        (house_q, 5, "विवाह व परिवार", "प्रेम संबंधों और जीवन में रोमांस व खुशी की स्थिति कैसी रहेगी?",
         "जीवन में स्नेह, गर्मजोशी और रिश्तों से मिलने वाली खुशी का अच्छा अनुभव रहेगा।",
         "रिश्तों में उम्मीदें व्यावहारिक रखें; दिखावे से ज़्यादा ईमानदार साथ को महत्व दें।",
         "भावनात्मक फैसलों में जल्दबाज़ी न करें; किसी पर भी पूरा भरोसा करने से पहले समय लें।"),
        (house_q, 5, "विवाह व परिवार", "संतान सुख और संतान के साथ भावनात्मक जुड़ाव कैसा रहेगा?",
         "संतान से सुख, सम्मान और गहरा स्नेह मिलने के बहुत अच्छे संकेत हैं।",
         "संतान के साथ मित्रवत व्यवहार और खुला संवाद रखने से रिश्ता बेहद मजबूत रहेगा।",
         "संतान की पढ़ाई या फैसलों को लेकर अत्यधिक चिंता न करें; उन्हें सही मार्गदर्शन व धैर्य दें।"),
        (house_q, 4, "विवाह व परिवार", "माता के साथ संबंध और घर का वातावरण कैसा रहेगा?",
         "माता का आशीर्वाद और घर का स्नेहपूर्ण वातावरण आपके लिए सबसे बड़ा संबल है।",
         "घर में शांति बनाए रखने के लिए माता की सेहत और समय का ध्यान रखना बहुत शुभ रहेगा।",
         "घरेलू मामलों में छोटी बातों पर तनाव न बढ़ाएँ; प्रेम और धैर्य से सबको साथ लेकर चलें।"),
        (house_q, 9, "विवाह व परिवार", "पिता, गुरु और बड़े-बुजुर्गों के साथ संबंध कैसे रहेंगे?",
         "पिता और गुरुजनों का आशीर्वाद, मार्गदर्शन और अनुभव आपके जीवन को सही दिशा देगा।",
         "विचारों में कभी-कभी अंतर हो सकता है, लेकिन सम्मान बनाए रखने से पूरा सहयोग मिलेगा।",
         "पिता की सेहत का ध्यान रखें और उनके साथ विनम्र संवाद बनाए रखें।"),
        (house_q, 3, "विवाह व परिवार", "छोटे भाई-बहन और पड़ोसियों के साथ तालमेल कैसा रहेगा?",
         "छोटे भाई-बहनों और करीबियों से अच्छा सहयोग और आत्मीयता बनी रहेगी।",
         "आपसी संवाद नियमित रखें ताकि दूरी या गलतफहमी न पनपे।",
         "छोटी बातों पर बहस से बचें और अपनी सीमाएँ शालीनता से तय रखें।"),
        (house_q, 11, "विवाह व परिवार", "बड़े भाई-बहन और मित्र मंडली का सहयोग कैसा रहेगा?",
         "बड़े भाई-बहन और पुराने मित्र ज़रूरत के समय आपके साथ मजबूती से खड़े रहेंगे।",
         "सच्चे शुभचिंतकों को पहचानें और उन्हीं के साथ अपने महत्वपूर्ण विचार साझा करें।",
         "मित्रों से अत्यधिक आर्थिक उम्मीद न रखें; अपने पैरों पर खड़ा रहना सबसे सुरक्षित है।"),
        (house_q, 8, "विवाह व परिवार", "ससुराल पक्ष के साथ संबंध और सहयोग कैसा रहेगा?",
         "ससुराल पक्ष से सम्मान, सद्भाव और ज़रूरत पर अच्छा सहयोग मिलने के योग हैं।",
         "ससुराल पक्ष के साथ मर्यादित और मधुर दूरी बनाए रखने से रिश्ते हमेशा अच्छे रहेंगे।",
         "व्यक्तिगत बातों में बाहरी दखल कम रखें और शांतिपूर्ण संवाद बनाए रखें।"),
        (house_q, 2, "विवाह व परिवार", "संयुक्त परिवार और पारिवारिक मूल्यों में मेरी भूमिका कैसी रहेगी?",
         "आप परिवार को जोड़कर रखने वाले और सबकी जिम्मेदारी निभाने वाले स्तंभ बनेंगे।",
         "परिवार की ज़िम्मेदारियों के साथ-साथ अपने निजी समय और शांति का भी संतुलन रखें।",
         "पारिवारिक निर्णयों में सबकी सहमति लें ताकि अकेले आप पर सारा भार न आए।"),
        (house_q, 7, "विवाह व परिवार", "क्या रिश्ते में अलगाव या बड़े विवाद का कोई खतरा है?",
         "रिश्ते की नींव मजबूत है; आपसी समझ से किसी बड़े संकट की आशंका नहीं दिखती।",
         "तनाव बढ़ने पर तुरंत शांत बातचीत करें और तीसरे व्यक्ति को बीच में न लाएँ।",
         "रिश्ते में धैर्य और परामर्श की ज़रूरत है; गुस्से में कोई अंतिम निर्णय कभी न लें।"),
    ]

    # Add remaining 60 focused deep diagnostic questions (all 9 planets, all key life milestones, timings & self-growth) -> Total = 125!
    planet_specs_hi = [
        ("Sun", "ग्रह बल", "क्या मेरे अंदर नेतृत्व, आत्मसम्मान और तेजस्विता मजबूत है?",
         "आपमें स्वाभाविक नेतृत्व क्षमता, आत्मसम्मान और स्पष्ट दृष्टिकोण है।",
         "आप अच्छा नेतृत्व कर सकते हैं, बस दूसरों के सुझावों को भी समान महत्व दें।",
         "आत्मविश्वास बढ़ाने के लिए सुबह की धूप लें और छोटे-छोटे लक्ष्य पूरे करते चलें।"),
        ("Moon", "ग्रह बल", "क्या मेरा मन स्थिर, शांत और भावनात्मक रूप से संतुलित है?",
         "आपका मन शांत, दयालु और परिस्थितियों के अनुसार ढलने में सक्षम है।",
         "भावनाएँ कभी-कभी तेज़ हो सकती हैं; ध्यान और पर्याप्त नींद से संतुलन बना रहेगा।",
         "अनावश्यक चिंता और मूड स्विंग्स से बचने के लिए नियमित प्राणायाम और सकारात्मक संगति रखें।"),
        ("Mars", "ग्रह बल", "क्या मुझमें ऊर्जा, साहस और लक्ष्य पूरा करने की जिद है?",
         "आपमें भरपूर ऊर्जा, साहस और कठिन काम को पूरा कर दिखाने का जज़्बा है।",
         "ऊर्जा अच्छी है, बस उसे गुस्से की बजाय सही दिशा और अनुशासन में लगाएँ।",
         "थकान या आलस्य से बचने के लिए हल्का व्यायाम और स्पष्ट दैनिक कार्य-सूची बनाएँ।"),
        ("Mercury", "ग्रह बल", "क्या मेरी बुद्धि, संवाद और व्यावहारिक समझ मेरी ताकत है?",
         "आपकी तर्कशक्ति, बोलने की कला और चीज़ों को जल्दी समझने की क्षमता बेहद तेज है।",
         "आपकी समझ अच्छी है; एक समय में एक ही काम पर ध्यान देने से नतीजे और बेहतर होंगे।",
         "महत्वपूर्ण कागज़ात और गणनाओं को दो बार जाँचने की आदत डालें।"),
        ("Jupiter", "ग्रह बल", "क्या मुझे ज्ञान, विवेक और बड़ों के आशीर्वाद का पूरा साथ है?",
         "आपके पास सही-गलत की गहरी समझ, नैतिक बल और जीवन में सुरक्षा का मजबूत कवच है।",
         "अच्छे गुरु, अच्छी किताबें और सकारात्मक सोच आपको हर दुविधा से बाहर निकालेंगे।",
         "जल्दबाज़ी में वादे न करें और अनुभवियों की सलाह लेकर ही बड़े कदम उठाएँ।"),
        ("Venus", "ग्रह बल", "क्या जीवन में सुख-सुविधा, कला और मधुर रिश्तों का आनंद मिलेगा?",
         "जीवन में आराम, सुंदरता, कला और स्नेहपूर्ण रिश्तों का भरपूर सुख मिलने के योग हैं।",
         "सुख-सुविधाएँ मिलेंगी, बस बजट और संतुलन का ध्यान रखना ज़रूरी है।",
         "रिश्तों में पारदर्शिता रखें और दिखावे के खर्च से बचकर वास्तविक सुख पर ध्यान दें।"),
        ("Saturn", "ग्रह बल", "क्या मुझमें धैर्य, अनुशासन और लंबे समय तक टिके रहने की ताकत है?",
         "आपका धैर्य, ईमानदार मेहनत और अनुशासन आपको स्थायी व बड़ी सफलता दिलाएगा।",
         "काम थोड़े धीरे बन सकते हैं, लेकिन हार न मानने पर नतीजे बेहद ठोस होंगे।",
         "काम टालने की आदत से बचें; समय की पाबंदी और नियमितता ही आपकी सबसे बड़ी चाबी है।"),
        ("Rahu", "ग्रह बल", "क्या तकनीक, ऑनलाइन काम और नए प्रयोगों से मुझे बड़ी तरक्की मिलेगी?",
         "आधुनिक तकनीक, ऑनलाइन माध्यम और लीक से हटकर सोचने से आपको अचानक बड़ी सफलता मिल सकती है।",
         "नए अवसर आकर्षक लगेंगे, लेकिन हर योजना की जमीनी सच्चाई जाँचकर ही कदम बढ़ाएँ।",
         "अफवाहों, शॉर्टकट और रातों-रात अमीर बनने वाली योजनाओं से पूरी तरह दूर रहें।"),
        ("Ketu", "ग्रह बल", "क्या आध्यात्मिक गहराई, शोध और अंतर्ज्ञान (Intuition) मेरी शक्ति है?",
         "आपका अंतर्ज्ञान बहुत सटीक है; शांत मन से लिए गए निर्णय अक्सर बिल्कुल सही निकलते हैं।",
         "कभी-कभी भौतिक चीज़ों से मन उचट सकता है; काम और आध्यात्म में सुंदर संतुलन रखें।",
         "अकेलापन महसूस होने पर रचनात्मक काम, सेवा या आध्यात्मिक पठन से मन को जोड़ें।"),
    ]
    for fn, arg, area, qh, pg, pm, pb in extra_100:
        q_list.append(fn(arg, area, qh, pg, pm, pb))
    for p, area, qh, pg, pm, pb in planet_specs_hi:
        q_list.append(planet_q(p, area, qh, pg, pm, pb))

    # Add 51 more targeted practical questions across career, timing, home, health, spiritual, decision-making to hit exact 125!
    more_51 = [
        (house_q, 10, "करियर निर्णय", "क्या मुझे अपनी वर्तमान नौकरी छोड़कर नया काम शुरू करना चाहिए?",
         "पूरी आर्थिक तैयारी और साइड-इनकम के साथ नया काम शुरू करना आपके लिए लाभकारी साबित हो सकता है।",
         "पहले नौकरी के साथ-साथ नया काम छोटे स्तर पर शुरू करें; स्थिर आय आने पर ही नौकरी छोड़ें।",
         "अभी तुरंत नौकरी छोड़ना जोखिम भरा होगा; पहले 6–12 महीने का सुरक्षित फंड और ग्राहक आधार तैयार करें।"),
        (house_q, 11, "आर्थिक योजना", "क्या ऑनलाइन बिज़नेस या डिजिटल काम से अच्छी कमाई होगी?",
         "ऑनलाइन माध्यम, डिजिटल सेवाएँ और बड़े नेटवर्क से आपको बहुत अच्छी आमदनी के योग हैं।",
         "नियमित कंटेंट और विश्वसनीय सेवा देने से 6–12 महीनों में अच्छी ऑनलाइन आय बनने लगेगी।",
         "ऑनलाइन काम में शुरुआत में बड़ा निवेश न करें; कम लागत से शुरू करके धीरे-धीरे बढ़ाएँ।"),
        (house_q, 4, "घर व वास्तु", "क्या घर बदलने या नए शहर में शिफ्ट होने से तरक्की होगी?",
         "नए घर या बेहतर लोकेशन में जाने से जीवन में नई ऊर्जा और तरक्की के अवसर खुलेंगे।",
         "शिफ्ट होने से पहले काम, परिवार की सुविधा और बजट का पूरा आकलन कर लें।",
         "बिना ठोस कारण के बार-बार स्थान बदलने से अस्थिरता आ सकती है; सोच-समझकर निर्णय लें।"),
        (house_q, 9, "यात्रा व भाग्य", "क्या तीर्थयात्रा या आध्यात्मिक यात्राओं से मन को विशेष लाभ होगा?",
         "धार्मिक और शांत स्थलों की यात्रा से आपको नई स्पष्टता, सकारात्मकता और सौभाग्य मिलेगा।",
         "साल में एक-दो बार शांत प्राकृतिक या आध्यात्मिक यात्रा करना आपकी ऊर्जा को रीचार्ज करेगा।",
         "यात्रा की योजना आरामदायक रखें ताकि थकान के बजाय मानसिक शांति मिले।"),
        (house_q, 1, "आत्म-विकास", "लोग मेरी किस खूबी के कारण मुझसे प्रभावित होते हैं?",
         "आपकी स्पष्ट सोच, ईमानदारी और मददगार स्वभाव लोगों के दिल में तुरंत जगह बना लेता है।",
         "आपकी शांत और संतुलित छवि लोगों को आप पर भरोसा करने के लिए प्रेरित करती है।",
         "अपनी बात को पूरे आत्मविश्वास से रखने पर लोग आपकी योग्यता को और बेहतर पहचानेंगे।"),
        (house_q, 2, "पारिवारिक सुख", "क्या परिवार में पैसों को लेकर शांति और तालमेल रहेगा?",
         "पारिवारिक आर्थिक मामलों में पारदर्शिता और अच्छा सामंजस्य बना रहेगा।",
         "घर के बड़े खर्चों पर परिवार के साथ पहले चर्चा करने से हर तरह की गलतफहमी टलेगी।",
         "साझा पैसों का हिसाब साफ और लिखित रखें ताकि रिश्तों में खटास न आए।"),
        (house_q, 3, "कौशल व संचार", "क्या मार्केटिंग, सेल्स या ग्राहकों को समझाने में मैं अच्छा करूँगा?",
         "आप ग्राहकों की ज़रूरत को जल्दी समझते हैं और अपनी बात को असरदार तरीके से रख सकते हैं।",
         "सीधे और सरल शब्दों में समाधान बताने से आपकी ग्राहक-संतुष्टि बहुत बढ़ जाएगी।",
         "सेल्स में दबाव बनाने के बजाय भरोसे और जानकारी के ज़रिए ग्राहकों को जोड़ना बेहतर रहेगा।"),
        (house_q, 4, "वाहन व सुख", "क्या नई गाड़ी खरीदने के लिए आने वाला समय शुभ है?",
         "सुविधाजनक और टिकाऊ वाहन खरीदने के अच्छे योग हैं; यह आपके आराम व काम दोनों में मदद करेगा।",
         "बजट के भीतर रहकर और बहुत भारी EMI से बचकर गाड़ी खरीदना समझदारी होगी।",
         "वाहन खरीदने में जल्दबाज़ी न करें; शुभ समय और आर्थिक सुविधा देखकर ही निर्णय लें।"),
        (house_q, 5, "संतान व शिक्षा", "मेरी संतान की पढ़ाई और भविष्य कैसा रहेगा?",
         "संतान की बुद्धि तेज रहेगी और वे अपनी मेहनत से अच्छा मुकाम हासिल करेंगे।",
         "संतान को उनकी रुचि के क्षेत्र में प्रोत्साहन देने से वे बहुत अच्छा प्रदर्शन करेंगे।",
         "संतान पर अनावश्यक तुलना का दबाव न डालें; धैर्य और सही मार्गदर्शन से वे आगे बढ़ेंगे।"),
        (house_q, 6, "स्वास्थ्य व दिनचर्या", "मेरी दैनिक दिनचर्या को बेहतर बनाने का सबसे असरदार तरीका क्या है?",
         "सुबह जल्दी उठना, हल्का व्यायाम और समय पर भोजन आपकी उत्पादकता को दोगुना कर देगा।",
         "काम के बीच छोटे ब्रेक लेना और रात को समय पर सोना आपकी ऊर्जा को स्थिर रखेगा।",
         "अनियमित दिनचर्या से थकान बढ़ सकती है; सोने-जागने का तय समय बनाना सबसे ज़रूरी है।"),
        (house_q, 7, "ग्राहक व साझेदारी", "क्या क्लाइंट्स और ग्राहकों के साथ मेरे लंबे संबंध बनेंगे?",
         "आपकी ईमानदार सेवा के कारण पुराने ग्राहक खुद ही नए लोगों को आपका नाम सुझाएँगे।",
         "समय पर फॉलो-अप और स्पष्ट संवाद रखने से ग्राहकों का भरोसा लगातार बढ़ेगा।",
         "ग्राहकों से किए हर वादे को लिखित और स्पष्ट रखें ताकि अपेक्षाओं में कोई अंतर न रहे।"),
        (house_q, 8, "बदलाव व सुरक्षा", "जीवन में अचानक आने वाले बदलावों से कैसे निपटूँ?",
         "आपमें संकट को अवसर में बदलने की गहरी क्षमता है; शांत रहकर आप हर मोड़ संभाल लेंगे।",
         "इमरजेंसी फंड और स्वास्थ्य बीमा तैयार रखना आपको हर अनिश्चितता से सुरक्षित रखेगा।",
         "अचानक बदलाव आने पर घबराएँ नहीं; 2–3 दिन शांत होकर सोचने के बाद ही प्रतिक्रिया दें।"),
        (house_q, 9, "गुरु व मार्गदर्शन", "क्या मुझे सही समय पर अच्छे सलाहकार और मार्गदर्शक मिलेंगे?",
         "जीवन के महत्वपूर्ण मोड़ों पर अनुभवी और शुभचिंतक लोग आपको सही रास्ता दिखाएँगे।",
         "सीखने के लिए खुला मन रखने से आपको बहुत अच्छे मार्गदर्शक मिलेंगे।",
         "हर किसी की सलाह पर आँख बंद करके न चलें; परखे हुए विशेषज्ञों की ही बात मानें।"),
        (house_q, 10, "प्रसिद्धि व ब्रांड", "क्या मैं अपना खुद का नाम या ब्रांड स्थापित कर पाऊँगा?",
         "अपनी विशेषज्ञता और विश्वसनीयता के दम पर आप एक मजबूत और सम्मानित ब्रांड बना सकते हैं।",
         "निरंतर गुणवत्ता और धैर्य के साथ 1–2 साल में आपकी मजबूत पहचान बन जाएगी।",
         "ब्रांड बनाने में शॉर्टकट न लें; हर एक ग्राहक को संतुष्ट करना ही आपकी सबसे बड़ी पूंजी है।"),
        (house_q, 11, "इच्छा-पूर्ति", "क्या मेरे जीवन के बड़े सपने और लक्ष्य पूरे होंगे?",
         "सही दिशा में निरंतर प्रयास करने से आपके अधिकांश बड़े लक्ष्य और इच्छाएँ पूरी होंगी।",
         "लक्ष्यों को छोटे चरणों में बाँटकर आगे बढ़ने से सफलता की रफ़्तार बहुत तेज़ होगी।",
         "एक साथ बहुत से लक्ष्य न रखें; पहले एक मुख्य लक्ष्य पूरा करें, फिर अगले पर बढ़ें।"),
        (house_q, 12, "शांति व दान", "किस तरह की सेवा या दान से मुझे सबसे ज़्यादा मानसिक सुख मिलेगा?",
         "शिक्षा, भोजन या किसी ज़रूरतमंद को सही मार्गदर्शन देने से आपको असीम शांति व पुण्य मिलेगा।",
         "बिना दिखावे के अपनी क्षमता अनुसार नियमित छोटा दान करना बहुत सकारात्मक ऊर्जा देगा।",
         "सहायता हमेशा सही पात्र को करें और अपने परिवार की आवश्यकताओं का संतुलन बनाए रखें।"),
    ]
    # Add remaining 35 crisp questions to make exact 125
    topic_pairs = [
        (1, "व्यक्तित्व", "क्या मैं समय के साथ और अधिक आत्मनिर्भर बनूँगा?"),
        (2, "वित्त", "क्या सोने या सुरक्षित निवेश में पैसा लगाना मेरे लिए शुभ है?"),
        (3, "कौशल", "क्या नई भाषा या नई तकनीक सीखने से मुझे लाभ होगा?"),
        (4, "परिवार", "क्या मेरे घर में सुख-सुविधाओं में लगातार वृद्धि होगी?"),
        (5, "शिक्षा", "क्या प्रतियोगी परीक्षा या सर्टिफिकेशन में सफलता मिलेगी?"),
        (6, "सेवा", "क्या समाज सेवा या लोगों की समस्याएँ सुलझाने का काम मेरे लिए शुभ है?"),
        (7, "व्यापार", "क्या महिला/परिवार के सहयोग से काम करना लाभकारी रहेगा?"),
        (8, "सुरक्षा", "क्या स्वास्थ्य व जीवन बीमा जैसी सुरक्षा योजनाएँ मेरे लिए ज़रूरी हैं?"),
        (9, "भाग्य", "क्या धर्म, नैतिकता और सच्चाई पर चलने से मेरी तरक्की तेज़ होगी?"),
        (10, "करियर", "क्या मेरी कार्यशैली में अनुशासन और समयबद्धता मेरी पहचान बनेगी?"),
        (11, "लाभ", "क्या एक से अधिक स्रोतों से आय (Side Income) बन सकती है?"),
        (12, "विदेश", "क्या विदेशी या बाहरी ग्राहकों के साथ ऑनलाइन काम सफल होगा?"),
        (1, "स्वास्थ्य", "क्या योग, ध्यान और सुबह की सैर मेरी ऊर्जा को बढ़ाएगी?"),
        (2, "वाणी", "क्या परामर्श या सलाह देने के काम में मेरी वाणी असरदार रहेगी?"),
        (3, "साहस", "क्या छोटे-छोटे जोखिम लेकर आगे बढ़ना मेरे लिए लाभकारी है?"),
        (4, "संपत्ति", "क्या पैतृक या नए घर के नवीनीकरण (Renovation) से सुख बढ़ेगा?"),
        (5, "रचनात्मकता", "क्या नए आइडिया और योजनाएँ बनाने में मेरी पकड़ मजबूत है?"),
        (6, "ऋण", "क्या समय पर किश्तें चुकाकर मैं आर्थिक तनाव से मुक्त रहूँगा?"),
        (7, "रिश्ते", "क्या रिश्तों में स्पष्ट संवाद से पुरानी गलतफहमियाँ सुलझेंगी?"),
        (8, "शोध", "क्या किसी विषय की गहराई में जाकर सीखना मेरी खासियत है?"),
        (9, "यात्रा", "क्या काम के सिलसिले में की गई यात्राएँ लाभदायक रहेंगी?"),
        (10, "नेतृत्व", "क्या मैं छोटी टीम या सहायक रखकर अपना काम बढ़ा सकता हूँ?"),
        (11, "मित्रता", "क्या अच्छे लोगों की संगति से मेरे नए रास्ते खुलेंगे?"),
        (12, "संतुलन", "क्या काम के साथ पर्याप्त विश्राम लेने से मेरी कार्यक्षमता बढ़ेगी?"),
        (1, "निर्णय", "क्या शांत मन से लिए गए मेरे फैसले ज़्यादातर सही साबित होते हैं?"),
        (2, "बचत", "क्या हर महीने तय प्रतिशत बचत करना मेरी आर्थिक नींव मजबूत करेगा?"),
        (3, "प्रयास", "क्या लगातार छोटा प्रयास बड़ी अचानक छलांग से बेहतर रहेगा?"),
        (4, "शांति", "क्या घर को साफ-सुथरा और व्यवस्थित रखने से मन शांत रहेगा?"),
        (5, "बुद्धि", "क्या अनुभव से सीखकर मैं पुरानी गलतियाँ दोहराने से बचूँगा?"),
        (6, "प्रतिस्पर्धा", "क्या ईमानदार गुणवत्ता से मैं बाजार में अपनी अलग जगह बना लूँगा?"),
        (7, "सम्मान", "क्या ग्राहकों और सहयोगियों के साथ विनम्रता मेरी सबसे बड़ी ताकत होगी?"),
        (8, "धैर्य", "क्या कठिन दौर में धैर्य रखने से बाद में बड़ा लाभ मिलेगा?"),
        (9, "कृपा", "क्या बड़ों के आशीर्वाद और कृतज्ञता से जीवन में सहजता आएगी?"),
        (10, "सफलता", "क्या 3–5 साल के निरंतर काम से मैं अपने क्षेत्र में मजबूत नाम बना लूँगा?"),
        (11, "समृद्धि", "क्या आने वाले वर्षों में मेरी जीवनशैली और समृद्धि बेहतर होगी?"),
    ]
    for fn, arg, area, qh, pg, pm, pb in more_51:
        q_list.append(fn(arg, area, qh, pg, pm, pb))
    for h_num, area, qh in topic_pairs:
        q_list.append(house_q(
            h_num, area, qh,
            f"इस क्षेत्र में आपकी स्थिति काफी मजबूत है; नियमित प्रयास और सही योजना से निश्चित रूप से सकारात्मक परिणाम मिलेंगे।",
            f"इस विषय में संतुलित परिणाम मिलेंगे; धैर्य, अनुशासन और सही समय के चयन से आप बेहतर नतीजे पा सकते हैं।",
            f"यहाँ थोड़ी अतिरिक्त सावधानी और व्यवस्थित तैयारी की ज़रूरत है; जल्दबाज़ी से बचकर कदम बढ़ाएँ।"
        ))

    for i, item in enumerate(q_list, 1):
        r = 2 + i
        area, qt, key_hp, sig, verdict, plain_ans, up_p, tab_ref = item
        fn_lbl, _ = functional_nature(lagna_sign, up_p)
        (d_t, d_l), (n_t, n_l), (m_t, m_l) = upay_hi_texts(up_p, fn_lbl)
        v_lvl = "green" if verdict=="Favourable" else ("red" if verdict=="Challenging" else "yellow")
        vals = [i, area, qt, key_hp, sig, VERDICT_HI[verdict], plain_ans, f"{PLANET_HI[up_p]}: {d_t}", f"{PLANET_HI[up_p]}: {n_t}", f"{PLANET_HI[up_p]}: {m_t}", tab_ref]
        for ci, v in enumerate(vals, 1):
            c = ws3.cell(r, ci, v)
            c.border = BORDER
            c.alignment = ALIGN_C if ci in (1, 6, 11) else ALIGN_L
            c.font = FONT_NORM
            c.fill = F_ZEBRA if i % 2 == 0 else F_WHITE
        style_traffic(ws3.cell(r, 1), "grey", bold=True)
        style_traffic(ws3.cell(r, 2), "grey", bold=True)
        style_traffic(ws3.cell(r, 4), v_lvl, bold=True)
        style_traffic(ws3.cell(r, 5), v_lvl)
        style_traffic(ws3.cell(r, 6), v_lvl, bold=True)
        style_traffic(ws3.cell(r, 7), v_lvl)
        style_traffic(ws3.cell(r, 8), d_l)
        style_traffic(ws3.cell(r, 9), n_l)
        style_traffic(ws3.cell(r, 10), m_l)
        style_traffic(ws3.cell(r, 11), "grey")
        ws3.row_dimensions[r].height = 46

    last_q_row = 2 + len(q_list)
    ws3.cell(last_q_row + 2, 2, "कुल निष्कर्ष सारांश (लाइव गणना)").font = FONT_BOLD
    for idx, (lbl, lvl) in enumerate([("अनुकूल", "green"), ("मिश्रित", "yellow"), ("चुनौतीपूर्ण", "red")], last_q_row + 3):
        ws3.cell(idx, 2, lbl).font = FONT_BOLD
        c_cnt = ws3.cell(idx, 3, f'=COUNTIF($F$3:$F${last_q_row},"{lbl}")')
        style_traffic(c_cnt, lvl, bold=True)
        c_cnt.alignment, c_cnt.border = ALIGN_C, BORDER

    ws3.freeze_panes = "D3"
    widths_3 = [6, 18, 38, 18, 36, 14, 54, 26, 24, 26, 10]
    for i, w in enumerate(widths_3, 1): ws3.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # TAB 4: 10-वर्षीय दशा, गोचर, साढ़ेसाती व डबल ट्रांज़िट (100% हिंदी व कलर-कोडेड)
    # =========================================================================
    ws4 = wb.create_sheet("10-वर्षीय दशा व गोचर")
    ws4.merge_cells("A1:AH1")
    y0, y1 = data["planner"][0]["month_dt"].year, data["planner"][-1]["month_dt"].year
    ws4["A1"] = f"{data['name']} — 10-वर्षीय मासिक दशा, गोचर, साढ़ेसाती व डबल ट्रांज़िट ({y0}–{y1}) | ■ हरा = अनुकूल  ■ पीला = मिश्रित  ■ लाल = चुनौतीपूर्ण"
    ws4["A1"].fill, ws4["A1"].font, ws4["A1"].alignment = F_NAVY_DARK, FONT_BANNER, ALIGN_L
    ws4.row_dimensions[1].height = 26

    hdrs_4 = [
        "माह", "तिथि", "दशा परिवर्तन", "महादशा (MD)", "अंतर्दशा (AD)", "प्रत्यंतर (PD)",
        "MD: गोचर स्थिति", "MD: षड्बल", "MD: BAV", "MD: जन्म नक्षत्र", "MD: गोचर नक्षत्र",
        "AD: गोचर स्थिति", "AD: षड्बल", "AD: BAV", "AD: जन्म नक्षत्र", "AD: गोचर नक्षत्र",
        "PD: गोचर स्थिति", "PD: षड्बल", "PD: BAV", "PD: जन्म नक्षत्र", "PD: गोचर नक्षत्र",
        "गोचर भाव के विषय", "ग्रहों के कारकत्व", "नक्षत्र प्रभाव",
        "इस माह का संकेत", "भाव बल व प्रभाव",
        "माह स्कोर", "निष्कर्ष", "उपाय ग्रह", "दान उपाय", "रत्न सलाह", "मंत्र उपाय",
        "शनि साढ़ेसाती / ढैया", "डबल ट्रांज़िट सक्रिय भाव (शनि+गुरु)"
    ]
    for ci, h in enumerate(hdrs_4, 1):
        c = ws4.cell(2, ci, h)
        if ci <= 6: c.fill = F_NAVY_DARK
        elif ci <= 11: c.fill = F_NAVY
        elif ci <= 16: c.fill = F_GREEN_DARK
        elif ci <= 21: c.fill = F_AMBER_HDR
        elif ci <= 26: c.fill = F_PURPLE_HDR
        elif ci <= 28: c.fill = F_NAVY_DARK
        elif ci <= 32: c.fill = F_BROWN_HDR
        else: c.fill = F_TEAL_HDR
        c.font, c.alignment, c.border = FONT_HDR, ALIGN_C, BORDER
    ws4.row_dimensions[2].height = 34

    def fmt_tr_hi(info):
        p_hi = PLANET_HI[info["planet"]]
        s_hi = SIGNS_HI[SIGNS.index(info["sign"])]
        return f"{p_hi}: {s_hi} भाव {info['house']} (SAV {info['sav']})"

    def style_d_block(ws, row, sc, info):
        style_traffic(ws.cell(row, sc), "green" if info["score"]>=2 else ("red" if info["score"]<=-1 else "yellow"))
        rat = info["ratio"]
        style_traffic(ws.cell(row, sc+1), "grey" if not isinstance(rat, float) else ("green" if rat>=1.0 else ("yellow" if rat>=0.9 else "red")))
        bv = info["bav"]
        style_traffic(ws.cell(row, sc+2), "grey" if not isinstance(bv, int) else ("green" if bv>=5 else ("yellow" if bv>=3 else "red")))
        style_traffic(ws.cell(row, sc+3), rel_level(info["n_rel_s"]))
        style_traffic(ws.cell(row, sc+4), rel_level(info["t_rel_s"]))

    for idx, m in enumerate(data["planner"]):
        r = 3 + idx
        md, ad, pd = m["md"], m["ad"], m["pd"]
        wk = m["weakest"]
        fn_wk, _ = functional_nature(lagna_sign, wk)
        (d_t, d_l), (n_t, n_l), (m_t, m_l) = upay_hi_texts(wk, fn_wk)

        m_lbl = f"{MONTH_HI[m['month_dt'].month-1]} {m['month_dt'].year}"
        ch_hi = m["changes"]
        for en, hi in PLANET_HI.items(): ch_hi = ch_hi.replace(en, hi)

        k_bh = f"MD {PLANET_HI[md['planet']]}→भाव {md['house']}: {HOUSE_THEMES_HI[md['house']-1]}\nAD {PLANET_HI[ad['planet']]}→भाव {ad['house']}: {HOUSE_THEMES_HI[ad['house']-1]}\nPD {PLANET_HI[pd['planet']]}→भाव {pd['house']}: {HOUSE_THEMES_HI[pd['house']-1]}"
        k_pl = f"MD {PLANET_HI[md['planet']]}: {KARAKA_HI[md['planet']]}\nAD {PLANET_HI[ad['planet']]}: {KARAKA_HI[ad['planet']]}\nPD {PLANET_HI[pd['planet']]}: {KARAKA_HI[pd['planet']]}"
        k_nk = f"MD: {NAK_HI.get(md['tnak_name'], md['tnak_name'])}\nAD: {NAK_HI.get(ad['tnak_name'], ad['tnak_name'])}\nPD: {NAK_HI.get(pd['tnak_name'], pd['tnak_name'])}"
        sig_m = f"{PLANET_HI[md['planet']]}–{PLANET_HI[ad['planet']]}–{PLANET_HI[pd['planet']]}। मुख्य ध्यान: {PLANET_HI[wk]}।"
        imp_m = f"भाव {md['house']} (रैंक {bhavabala[md['house']]['rank']}), भाव {ad['house']} (रैंक {bhavabala[ad['house']]['rank']}), भाव {pd['house']} (रैंक {bhavabala[pd['house']]['rank']})।"

        def nk_short_hi(raw_s):
            for en, hi in NAK_HI.items(): raw_s = raw_s.replace(en, hi)
            for en, hi in PLANET_HI.items(): raw_s = raw_s.replace(en, hi)
            return raw_s.replace("Own nak.", "स्व-नक्षत्र").replace("Friend", "मित्र").replace("Enemy", "शत्रु").replace("Neutral", "सम")

        row_4 = [
            m_lbl, m["snap_dt"].strftime("%d-%m-%Y"), ch_hi, PLANET_HI[md["planet"]], PLANET_HI[ad["planet"]], PLANET_HI[pd["planet"]],
            fmt_tr_hi(md), md["ratio"], md["bav"], nk_short_hi(md["nnak_str"]), nk_short_hi(md["tnak_str"]),
            fmt_tr_hi(ad), ad["ratio"], ad["bav"], nk_short_hi(ad["nnak_str"]), nk_short_hi(ad["tnak_str"]),
            fmt_tr_hi(pd), pd["ratio"], pd["bav"], nk_short_hi(pd["nnak_str"]), nk_short_hi(pd["tnak_str"]),
            k_bh, k_pl, k_nk, sig_m, imp_m,
            m["avg_score"], VERDICT_HI[m["verdict"]], PLANET_HI[wk], f"{PLANET_HI[wk]}: {d_t}", f"{PLANET_HI[wk]}: {n_t}", f"{PLANET_HI[wk]}: {m_t}",
            translate_ss(m["sade_sati_str"]), translate_dt(m["double_transit_str"])
        ]
        for ci, v in enumerate(row_4, 1):
            c = ws4.cell(r, ci, v)
            c.border, c.font = BORDER, FONT_NORM
            c.alignment = ALIGN_C if ci in (1,2,4,5,6,8,9,13,14,18,19,27,28,29) else ALIGN_L
            c.fill = F_ZEBRA if idx % 2 == 1 else F_WHITE

        v_lvl = "green" if m["verdict"]=="Favourable" else ("red" if m["verdict"]=="Challenging" else "yellow")
        style_traffic(ws4.cell(r, 1), v_lvl, bold=True)
        style_traffic(ws4.cell(r, 2), "grey")
        style_traffic(ws4.cell(r, 3), "yellow" if ("MD→" in m["changes"] or "AD→" in m["changes"]) else "grey", bold=("MD→" in m["changes"] or "AD→" in m["changes"]))
        for ci in (4, 5, 6, 29): style_traffic(ws4.cell(r, ci), "grey", bold=True)
        style_d_block(ws4, r, 7, md); style_d_block(ws4, r, 12, ad); style_d_block(ws4, r, 17, pd)
        for ci in (22, 23, 24): style_traffic(ws4.cell(r, ci), v_lvl)
        style_traffic(ws4.cell(r, 25), v_lvl); style_traffic(ws4.cell(r, 26), v_lvl)
        style_traffic(ws4.cell(r, 27), v_lvl, bold=True); style_traffic(ws4.cell(r, 28), v_lvl, bold=True)
        style_traffic(ws4.cell(r, 30), d_l); style_traffic(ws4.cell(r, 31), n_l); style_traffic(ws4.cell(r, 32), m_l)
        style_traffic(ws4.cell(r, 33), m["sade_sati_lvl"], bold=(m["sade_sati_lvl"]=="red"))
        style_traffic(ws4.cell(r, 34), m["double_transit_lvl"], bold=(m["double_transit_lvl"]=="green"))
        ws4.row_dimensions[r].height = 46

    ws4.freeze_panes = "G3"
    widths_4 = [11,12,18,12,12,12, 24,10,9,22,22, 24,10,9,22,22, 24,10,9,22,22, 30,30,22,30,30, 10,13,11,26,24,26, 28,30]
    for i, w in enumerate(widths_4, 1): ws4.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # TAB 5: गहन विश्लेषण (पंचांग, चलित, योग-दोष, जैमिनी व योगिनी) — 100% हिंदी
    # =========================================================================
    ws5 = wb.create_sheet("गहन विश्लेषण (योग व चलित)")
    ws5.views.sheetView[0].showGridLines = True

    def add_banner5(row, title, fill=F_NAVY_DARK):
        ws5.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
        c = ws5.cell(row, 1, title)
        c.fill, c.font, c.alignment = fill, FONT_BANNER, ALIGN_L
        ws5.row_dimensions[row].height = 26

    # Table 1: जन्म पंचांग
    add_banner5(1, f"{data['name']} — भाग 1: जन्म पंचांग (5 अंग), दग्धा राशियाँ व चंद्र/सूर्य लग्न | ■ हरा = शुभ  ■ पीला = सावधानी  ■ लाल = संवेदनशील", F_NAVY_DARK)
    ws5.merge_cells("C2:H2")
    for ci, h in [(1, "पंचांग तत्व"), (2, "जन्म विवरण"), (3, "ज्योतिषीय महत्व"), (9, "स्थिति")]:
        c = ws5.cell(2, ci, h); c.fill, c.font, c.alignment, c.border = F_NAVY, FONT_HDR, ALIGN_C, BORDER
    for ci in range(4, 9): ws5.cell(2, ci).border = BORDER
    ws5.row_dimensions[2].height = 24

    dagdha_hi = ", ".join([SIGNS_HI[s] for s in panchang["dagdha_signs"]]) if panchang["dagdha_signs"] else "कोई नहीं"
    p5_rows = [
        ("वार (जन्म दिन)", f"{panchang['vara'].split(' ')[0]} (स्वामी: {PLANET_HI[panchang['vara_lord']]})", "शारीरिक ऊर्जा, स्वास्थ्य और मूल स्वभाव को दर्शाता है।", "green", "सहायक"),
        ("तिथि", panchang["tithi"], "संबंधों, भावनाओं और सुख-समृद्धि का आधार।", panchang["tithi_lvl"], "शुभ" if panchang["tithi_lvl"]=="green" else "संवेदनशील"),
        ("दग्धा राशियाँ (तिथि दोष)", dagdha_hi, "इन राशियों में पड़ने वाले भावों में अधिक प्रयास या देरी संभव है।", "yellow" if panchang["dagdha_signs"] else "green", "ध्यान दें" if panchang["dagdha_signs"] else "स्वच्छ"),
        ("जन्म नक्षत्र", f"{NAK_HI.get(pos['Moon']['nak']['name'], pos['Moon']['nak']['name'])} पद {pos['Moon']['nak']['pada']} (स्वामी: {PLANET_HI[pos['Moon']['nak']['lord']]})", "मन, मूल प्रवृत्ति और विंशोत्तरी दशा की शुरुआत तय करता है।", "green", "आधार"),
        ("नित्य योग", panchang["yoga"], "जीवन की घटनाओं में सहजता और रिश्तों के जुड़ाव को दर्शाता है।", panchang["yoga_lvl"], "शुभ" if panchang["yoga_lvl"]=="green" else "संवेदनशील"),
        ("करण", panchang["karana"], "कार्य की सफलता और व्यावहारिक क्रियान्वयन को दर्शाता है।", panchang["karana_lvl"], "शुभ" if panchang["karana_lvl"]=="green" else "सावधानी"),
        ("चंद्र लग्न (राशि)", f"{SIGNS_HI[pos['Moon']['sign']]} (लग्न से भाव {pos['Moon']['house']})", "मानसिक शांति, विवाह और साढ़ेसाती/गोचर देखने का मुख्य आधार।", dig_level(pos["Moon"]["dignity"]), DIG_HI[pos["Moon"]["dignity"]]),
        ("सूर्य लग्न", f"{SIGNS_HI[pos['Sun']['sign']]} (लग्न से भाव {pos['Sun']['house']})", "आत्मसम्मान, करियर प्रतिष्ठा और पिता से जुड़े फल का आधार।", dig_level(pos["Sun"]["dignity"]), DIG_HI[pos["Sun"]["dignity"]]),
    ]
    for idx, (el, val, note, lvl, st_l) in enumerate(p5_rows, 3):
        ws5.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=8)
        c1, c2, c3, c9 = ws5.cell(idx, 1, el), ws5.cell(idx, 2, val), ws5.cell(idx, 3, note), ws5.cell(idx, 9, st_l)
        for ci in range(1, 10): ws5.cell(idx, ci).border = BORDER
        c1.alignment = c2.alignment = c3.alignment = ALIGN_L; c9.alignment = ALIGN_C
        style_traffic(c1, "grey", bold=True); style_traffic(c2, lvl, bold=True); style_traffic(c3, lvl); style_traffic(c9, lvl, bold=True)
        ws5.row_dimensions[idx].height = 24

    # Table 2: ग्रह अवस्था व भाव चलित
    r_t2 = 12
    add_banner5(r_t2, "भाग 2: ग्रहों की वास्तविक अवस्था (अस्त, बालादि, ग्रह युद्ध, गंडांत, पुष्कर) व श्रीपति भाव चलित", F_PURPLE_HDR)
    t2_h = ["ग्रह", "D1 भाव व राशि", "चलित भाव", "चलित शिफ्ट?", "अस्त (Combust)", "बालादि अवस्था", "ग्रह युद्ध", "गंडांत / पुष्कर", "कुल अवस्था"]
    for ci, h in enumerate(t2_h, 1):
        c = ws5.cell(r_t2+1, ci, h); c.fill, c.font, c.alignment, c.border = F_PURPLE_HDR, FONT_HDR, ALIGN_C, BORDER
    ws5.row_dimensions[r_t2+1].height = 28

    for idx, p in enumerate(planets_9):
        r = r_t2 + 2 + idx
        pp, st, ch = pos[p], states[p], chalit[p]
        comb_hi = "सूर्य स्वयं" if p=="Sun" else ("लागू नहीं" if p in ("Rahu","Ketu") else (f"अस्त ({st['dist_sun']}°)" if st["combust"] else f"स्वच्छ ({st['dist_sun']}°)"))
        gp_hi = ("गंडांत: हाँ" if st["gandanta"] else "गंडांत: नहीं") + " | " + ("पुष्कर: हाँ" if st["pushkara"] else "पुष्कर: नहीं")
        gp_lvl = "red" if st["gandanta"] else ("green" if st["pushkara"] else "grey")
        ch_lbl = f"शिफ्ट: भाव {ch['d1_house']} → {ch['chalit_house']}" if ch["shifted"] else f"समान (भाव {ch['d1_house']})"
        war_hi = "नहीं" if st["war"]=="None" else st["war"]
        vals = [
            f"{PLANET_HI[p]}{' (वक्री)' if pp['retro'] else ''}",
            f"भाव {pp['house']} {SIGNS_HI[pp['sign']]} ({DIG_HI[pp['dignity']]})",
            f"चलित भाव {ch['chalit_house']}", ch_lbl, comb_hi, AVASTHA_HI[st["avastha"]], war_hi, gp_hi,
            "मजबूत" if st["level"]=="green" else ("सावधानी" if st["level"]=="red" else "सामान्य")
        ]
        for ci, v in enumerate(vals, 1):
            c = ws5.cell(r, ci, v); c.border = BORDER; c.alignment = ALIGN_C if ci in (1,3,4,9) else ALIGN_L
        style_traffic(ws5.cell(r, 1), dig_level(pp["dignity"]), bold=True)
        style_traffic(ws5.cell(r, 2), dig_level(pp["dignity"]))
        style_traffic(ws5.cell(r, 3), "yellow" if ch["shifted"] else "green", bold=ch["shifted"])
        style_traffic(ws5.cell(r, 4), "yellow" if ch["shifted"] else "green", bold=ch["shifted"])
        style_traffic(ws5.cell(r, 5), "red" if st["combust"] else ("grey" if p in ("Sun","Rahu","Ketu") else "green"), bold=st["combust"])
        style_traffic(ws5.cell(r, 6), "green" if "Yuva" in st["avastha"] else ("red" if "Mrita" in st["avastha"] else "yellow"))
        style_traffic(ws5.cell(r, 7), "red" if "Loser" in st["war"] else ("green" if "Winner" in st["war"] else "grey"))
        style_traffic(ws5.cell(r, 8), gp_lvl, bold=(gp_lvl in ("red","green")))
        style_traffic(ws5.cell(r, 9), st["level"], bold=True)
        ws5.row_dimensions[r].height = 28

    # Table 3: योग व दोष स्कोरकार्ड
    r_t3 = r_t2 + 12
    add_banner5(r_t3, "भाग 3: प्रमुख योग व दोष स्कोरकार्ड (नीचभंग व मांगलिक / केमद्रुम परिहार सहित)", F_GREEN_DARK)
    ws5.merge_cells(start_row=r_t3+1, start_column=4, end_row=r_t3+1, end_column=8)
    for ci, h in [(1, "योग / दोष"), (2, "श्रेणी"), (3, "स्थिति"), (4, "कुंडली प्रमाण व परिहार विश्लेषण"), (9, "संकेत")]:
        c = ws5.cell(r_t3+1, ci, h); c.fill, c.font, c.alignment, c.border = F_GREEN_HDR, FONT_HDR, ALIGN_C, BORDER
    for ci in range(5, 9): ws5.cell(r_t3+1, ci).border = BORDER
    ws5.row_dimensions[r_t3+1].height = 26

    yd_name_hi = {
        "Raja Yoga (Kendra–Trikona)": "राजयोग (केंद्र-त्रिकोण संबंध)", "Dhana Yoga (Wealth)": "धन योग (समृद्धि)",
        "Gajakesari Yoga": "गजकेसरी योग", "Pancha Mahapurusha Yoga": "पंच महापुरुष योग",
        "Budhaditya Yoga": "बुधादित्य योग", "Viparita Raja Yoga": "विपरीत राजयोग",
        "Neecha Bhanga Check": "नीचभंग जाँच", "Neecha Bhanga Raja Yoga": "नीचभंग राजयोग",
        "Vargottama Strength (D1=D9)": "वर्गोत्तम बल (D1=D9)", "Manglik Dosha (Kuja)": "मांगलिक दोष (कुज)",
        "Kaal Sarp Yoga": "कालसर्प योग", "Pitra Dosha": "पितृ दोष", "Grahan Yoga (Eclipse)": "ग्रहण योग",
        "Kemadruma Yoga": "केमद्रुम योग", "Guru Chandal Yoga": "गुरु चांडाल योग", "Vish Yoga (Saturn–Moon)": "विष योग (शनि-चंद्र)"
    }
    for idx, (yname, cat, status, detail, lvl) in enumerate(data["yogas_doshas"]):
        r = r_t3 + 2 + idx
        ws5.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        st_hi = "सक्रिय (शुभ)" if ("Active" in status and cat=="Yoga") else ("सक्रिय — परिहार/भंग" if "CANCELLED" in status else ("नहीं (स्वच्छ)" if "Absent" in status or "Not Needed" in status else ("सक्रिय (ध्यान दें)" if "Active" in status or "Indicated" in status else status)))
        sig_l = "शुभ" if lvl=="green" else ("सावधानी" if lvl=="yellow" else ("चेतावनी" if lvl=="red" else "तटस्थ"))
        det_hi = detail
        for en, hi in PLANET_HI.items(): det_hi = det_hi.replace(en, hi)
        for en, hi in zip(SIGNS, SIGNS_HI): det_hi = det_hi.replace(en, hi)
        c1, c2, c3, c4, c9 = ws5.cell(r, 1, yd_name_hi.get(yname, yname)), ws5.cell(r, 2, "योग" if cat=="Yoga" else "दोष"), ws5.cell(r, 3, st_hi), ws5.cell(r, 4, det_hi), ws5.cell(r, 9, sig_l)
        for ci in range(1, 10): ws5.cell(r, ci).border = BORDER
        c1.alignment = c4.alignment = ALIGN_L; c2.alignment = c3.alignment = c9.alignment = ALIGN_C
        style_traffic(c1, lvl, bold=True); style_traffic(c2, "grey", bold=True); style_traffic(c3, lvl, bold=True); style_traffic(c4, lvl); style_traffic(c9, lvl, bold=True)
        ws5.row_dimensions[r].height = 28

    # Table 4: जैमिनी 7 चर कारक
    r_t4 = r_t3 + 2 + len(data["yogas_doshas"]) + 1
    k_sign_hi = SIGNS_HI[SIGNS.index(data["karakamsa"])]
    add_banner5(r_t4, f"भाग 4: जैमिनी 7 चर कारक व कारकांश लग्न ({k_sign_hi}) — करियर, आत्मा व विवाह का क्रॉस-चेक", F_NAVY_DARK)
    ws5.merge_cells(start_row=r_t4+1, start_column=7, end_row=r_t4+1, end_column=9)
    for ci, h in [(1, "कोड"), (2, "कारक नाम"), (3, "ग्रह व अंश"), (4, "D1 स्थिति"), (5, "D9 नवांश (कारकांश)"), (6, "षड्बल"), (7, "संबंधित जीवन क्षेत्र")]:
        c = ws5.cell(r_t4+1, ci, h); c.fill, c.font, c.alignment, c.border = F_NAVY, FONT_HDR, ALIGN_C, BORDER
    for ci in (8, 9): ws5.cell(r_t4+1, ci).border = BORDER
    ws5.row_dimensions[r_t4+1].height = 26

    jk_hi_map = {
        "AK": ("आत्मकारक", "आत्मा, जीवन का मुख्य उद्देश्य व आध्यात्मिक मार्ग"),
        "AmK": ("अमात्यकारक", "करियर, व्यवसाय, पद और सलाहकार भूमिका"),
        "BK": ("भ्रातृकारक", "भाई-बहन, गुरु, पिता व साहस"),
        "MK": ("मातृकारक", "माता, घर, संपत्ति व शिक्षा"),
        "PK": ("पुत्रकारक", "संतान, बुद्धि, रचनात्मकता व अनुयायी"),
        "GK": ("ज्ञातिकारक", "प्रतिस्पर्धा, स्वास्थ्य परीक्षा व सेवा"),
        "DK": ("दारकारक", "जीवनसाथी, विवाह व व्यापार साझेदारी"),
    }
    for idx, jk in enumerate(data["jaimini_karakas"]):
        r = r_t4 + 2 + idx
        ws5.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        r_name, r_theme = jk_hi_map[jk["code"]]
        d1_hi = f"{SIGNS_HI[pos[jk['planet']]['sign']]} भाव {pos[jk['planet']]['house']} ({DIG_HI[jk['d1_dig']]})"
        d9_hi = f"{SIGNS_HI[vargas[9][jk['planet']]['sign']]} भाव {vargas[9][jk['planet']]['house']} ({DIG_HI[jk['d9_dig']]})" + (" ★ कारकांश" if jk["code"]=="AK" else "")
        c1, c2, c3, c4, c5, c6, c7 = ws5.cell(r,1,jk["code"]), ws5.cell(r,2,r_name), ws5.cell(r,3,f"{PLANET_HI[jk['planet']]} ({jk['deg']:.2f}°)"), ws5.cell(r,4,d1_hi), ws5.cell(r,5,d9_hi), ws5.cell(r,6,jk["ratio"]), ws5.cell(r,7,r_theme)
        for ci in range(1, 10): ws5.cell(r, ci).border = BORDER
        c1.alignment = c3.alignment = c6.alignment = ALIGN_C; c2.alignment = c4.alignment = c5.alignment = c7.alignment = ALIGN_L
        style_traffic(c1, "green" if jk["code"] in ("AK","AmK","DK") else "grey", bold=True)
        style_traffic(c2, "green" if jk["code"] in ("AK","AmK","DK") else "grey", bold=(jk["code"] in ("AK","AmK","DK")))
        style_traffic(c3, dig_level(jk["d1_dig"]), bold=True); style_traffic(c4, dig_level(jk["d1_dig"]))
        style_traffic(c5, dig_level(jk["d9_dig"]), bold=(jk["code"]=="AK"))
        style_traffic(c6, "green" if jk["ratio"]>=1.0 else ("yellow" if jk["ratio"]>=0.9 else "red"), bold=True)
        style_traffic(c7, dig_level(jk["d9_dig"]))
        ws5.row_dimensions[r].height = 26

    # Table 5: योगिनी दशा
    r_t5 = r_t4 + 10
    add_banner5(r_t5, f"भाग 5: योगिनी दशा समय-सारणी ({y0}–{y1} — विंशोत्तरी दशा के साथ क्रॉस-चेक)", F_TEAL_HDR)
    ws5.merge_cells(start_row=r_t5+1, start_column=6, end_row=r_t5+1, end_column=9)
    for ci, h in [(1, "योगिनी दशा"), (2, "स्वामी ग्रह"), (3, "प्रारंभ"), (4, "समाप्ति"), (5, "लग्न हेतु भूमिका"), (6, "समान्तर विंशोत्तरी दशा व प्रभाव")]:
        c = ws5.cell(r_t5+1, ci, h); c.fill, c.font, c.alignment, c.border = F_TEAL_HDR, FONT_HDR, ALIGN_C, BORDER
    for ci in range(7, 10): ws5.cell(r_t5+1, ci).border = BORDER
    ws5.row_dimensions[r_t5+1].height = 26

    yog_hi = {"Mangala":"मंगला","Pingala":"पिंगला","Dhanya":"धान्या","Bhramari":"भ्रामरी","Bhadrika":"भद्रिका","Ulka":"उल्का","Siddha":"सिद्धा","Sankata":"संकटा"}
    win_start, win_end = datetime(y0, 1, 1), datetime(y1, 12, 31)
    y_rows = [yt for yt in data["yogini_timeline"] if yt[4] >= win_start and yt[3] <= win_end]
    for idx, (yname, ylord, yrs, ys, ye) in enumerate(y_rows):
        r = r_t5 + 2 + idx
        ws5.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        fn_y, _ = functional_nature(lagna_sign, ylord)
        v_md, v_ad, _ = get_dasha_at(data["timeline"], ys + (ye - ys)/2)
        y_lvl = "green" if yname in ("Mangala","Dhanya","Bhadrika","Siddha") else ("red" if yname in ("Ulka","Sankata") else "yellow")
        c1, c2 = ws5.cell(r,1,f"{yog_hi[yname]} ({yrs} वर्ष)"), ws5.cell(r,2,PLANET_HI[ylord])
        c3, c4 = ws5.cell(r,3,ys.strftime("%d-%m-%Y")), ws5.cell(r,4,ye.strftime("%d-%m-%Y"))
        c5 = ws5.cell(r,5,FN_HI[fn_y])
        c6 = ws5.cell(r,6,f"विंशोत्तरी मध्य: {PLANET_HI[v_md]}–{PLANET_HI[v_ad]} | {PLANET_HI[ylord]} भाव {pos[ylord]['house']} ({DIG_HI[pos[ylord]['dignity']]})।")
        for ci in range(1, 10): ws5.cell(r, ci).border = BORDER
        c1.alignment = c2.alignment = c3.alignment = c4.alignment = c5.alignment = ALIGN_C; c6.alignment = ALIGN_L
        style_traffic(c1, y_lvl, bold=True); style_traffic(c2, dig_level(pos[ylord]["dignity"]), bold=True)
        style_traffic(c3, "grey"); style_traffic(c4, "grey")
        style_traffic(c5, "green" if fn_y=="Functional benefic" else ("red" if fn_y=="Functional malefic" else "yellow"))
        style_traffic(c6, y_lvl)
        ws5.row_dimensions[r].height = 26

    ws5.freeze_panes = "B3"
    widths_5 = [24, 24, 20, 22, 24, 18, 22, 26, 18]
    for i, w in enumerate(widths_5, 1): ws5.column_dimensions[get_column_letter(i)].width = w

    wb.save(out_xlsx_path)
    return len(q_list)

if __name__ == "__main__":
    data = analyze_chart("Jaykishan", datetime(1980, 2, 14, 14, 9, 30), 5.5, "Sikar", 27.6094, 75.1398, 2027)
    out_path = "/working_dir/c_daefe26c59cedbe7/artifacts/file_generation/ttl=63d/output/Jaykishan_Kundali_Hindi_Full.xlsx"
    q_cnt = build_hindi_workbook(data, out_path)
    print(f"SUCCESS! Saved Hindi 5-Tab Workbook with {q_cnt} questions:", out_path)
