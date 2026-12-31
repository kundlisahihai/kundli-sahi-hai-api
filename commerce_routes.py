"""
Kundli Sahi Hai — Commerce, Pricing, Coupons, Loyalty & Razorpay Checkout Router
Mounted onto FastAPI app in app.py.

Environment variables (set securely in Render Dashboard — NEVER in frontend code):
  - SUPABASE_URL              (default: https://xkihqbgowbkddpfkpssu.supabase.co)
  - SUPABASE_SERVICE_ROLE_KEY (Supabase Secret/service_role key for server-side reads/updates)
  - RAZORPAY_KEY_ID           (Public Razorpay Key ID: rzp_live_... or rzp_test_...)
  - RAZORPAY_KEY_SECRET       (Private Razorpay Key Secret for order creation & HMAC verification)
  - N8N_WEBHOOK_URL           (default: https://kundlisahihai.app.n8n.cloud/webhook/kundli-consultation)
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import random
import re
import time
from datetime import date, datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

import httpx
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel, Field

commerce_router = APIRouter(tags=["commerce"])

SUPABASE_URL = os.getenv("SUPABASE_URL", "https://xkihqbgowbkddpfkpssu.supabase.co").rstrip("/")
SUPABASE_SERVICE_ROLE_KEY = os.getenv("SUPABASE_SERVICE_ROLE_KEY", "").strip()
RAZORPAY_KEY_ID = os.getenv("RAZORPAY_KEY_ID", "").strip()
RAZORPAY_KEY_SECRET = os.getenv("RAZORPAY_KEY_SECRET", "").strip()
N8N_WEBHOOK_URL = os.getenv(
    "N8N_WEBHOOK_URL",
    "https://kundlisahihai.app.n8n.cloud/webhook/kundli-consultation",
).strip()

DEFAULT_SETTINGS: Dict[str, Any] = {
    "id": 1,
    "first_order_free_enabled": True,
    "first_order_free_limit": 30,
    "first_order_free_used": 0,
    "loyalty_enabled": True,
    "silver_name_hi": "तारा सदस्य",
    "silver_name_en": "Tara Member",
    "silver_min_inr": 500,
    "silver_extra_pct": 10,
    "gold_name_hi": "नक्षत्र सदस्य",
    "gold_name_en": "Nakshatra Member",
    "gold_min_inr": 2000,
    "gold_extra_pct": 20,
}

FAKE_MOBILE_NUMBERS = {
    "6666666666", "7777777777", "8888888888", "9999999999",
    "9876543210", "9123456789", "8888888880", "9000000000",
    "8000000000", "7000000000", "6000000000",
}


def _sb_headers() -> Dict[str, str]:
    if not SUPABASE_SERVICE_ROLE_KEY:
        raise HTTPException(
            status_code=503,
            detail="Server payment/catalog configuration pending (SUPABASE_SERVICE_ROLE_KEY).",
        )
    headers = {
        "apikey": SUPABASE_SERVICE_ROLE_KEY,
        "Content-Type": "application/json",
    }
    # Legacy JWT service_role keys need Authorization: Bearer; new sb_secret_ keys use apikey only
    if not SUPABASE_SERVICE_ROLE_KEY.startswith("sb_"):
        headers["Authorization"] = f"Bearer {SUPABASE_SERVICE_ROLE_KEY}"
    return headers


def normalize_indian_mobile(raw: str) -> str:
    digits = re.sub(r"\D+", "", str(raw or ""))
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    if len(digits) != 10 or digits[0] not in "6789":
        raise ValueError("कृपया मान्य 10-अंकीय भारतीय मोबाइल नंबर दर्ज करें (6, 7, 8 या 9 से शुरू)।")
    if digits in FAKE_MOBILE_NUMBERS or len(set(digits)) <= 2:
        raise ValueError("कृपया अपना वास्तविक WhatsApp मोबाइल नंबर दर्ज करें।")
    return digits


def _sign_token(payload: Dict[str, Any]) -> str:
    secret = (RAZORPAY_KEY_SECRET or SUPABASE_SERVICE_ROLE_KEY or "ksh-fallback-key").encode("utf-8")
    body = json.dumps(payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    b64 = base64.urlsafe_b64encode(body).decode("ascii")
    sig = hmac.new(secret, b64.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{b64}.{sig}"


def _verify_token(token: str, max_age_sec: int = 3600) -> Dict[str, Any]:
    secret = (RAZORPAY_KEY_SECRET or SUPABASE_SERVICE_ROLE_KEY or "ksh-fallback-key").encode("utf-8")
    try:
        b64, sig = token.split(".", 1)
    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid checkout token.")
    expected = hmac.new(secret, b64.encode("ascii"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
        raise HTTPException(status_code=400, detail="Checkout token signature invalid.")
    try:
        data = json.loads(base64.urlsafe_b64decode(b64.encode("ascii")).decode("utf-8"))
    except Exception:
        raise HTTPException(status_code=400, detail="Malformed checkout token.")
    if time.time() - float(data.get("ts", 0)) > max_age_sec:
        raise HTTPException(status_code=400, detail="Checkout session expired. Please try again.")
    return data


def _sb_get(path: str, params: Optional[Dict[str, str]] = None) -> Any:
    url = f"{SUPABASE_URL}/rest/v1/{path.lstrip('/')}"
    with httpx.Client(timeout=15.0) as client:
        resp = client.get(url, headers=_sb_headers(), params=params)
    if resp.status_code >= 400:
        raise HTTPException(status_code=502, detail=f"Supabase read failed ({resp.status_code}).")
    return resp.json()


def _sb_patch(path: str, params: Dict[str, str], payload: Dict[str, Any]) -> None:
    url = f"{SUPABASE_URL}/rest/v1/{path.lstrip('/')}"
    headers = _sb_headers()
    headers["Prefer"] = "return=minimal"
    with httpx.Client(timeout=15.0) as client:
        resp = client.patch(url, headers=headers, params=params, json=payload)
    if resp.status_code >= 400:
        raise HTTPException(status_code=502, detail=f"Supabase update failed ({resp.status_code}).")


def _load_settings() -> Dict[str, Any]:
    rows = _sb_get("site_settings", {"select": "*", "id": "eq.1", "limit": "1"})
    if rows:
        merged = dict(DEFAULT_SETTINGS)
        merged.update(rows[0])
        return merged
    return dict(DEFAULT_SETTINGS)


def _load_product(product_code: str) -> Dict[str, Any]:
    rows = _sb_get("products", {"select": "*", "code": f"eq.{product_code}", "limit": "1"})
    if not rows:
        raise HTTPException(status_code=404, detail="Selected service/product not found.")
    prod = rows[0]
    if not prod.get("is_active", True):
        raise HTTPException(status_code=400, detail="This service is currently not active.")
    return prod


def _get_user_order_history(email: str, phone10: str) -> Tuple[int, int]:
    """
    Returns (prior_orders_count, rolling_12m_paid_inr) for anti-abuse First-Order-Free
    and Rolling 12-Month Loyalty Membership computation.
    """
    prior_count = 0
    annual_spend = 0
    cutoff_iso = (datetime.now(timezone.utc) - timedelta(days=365)).isoformat()

    seen_ids = set()
    queries = []
    if email:
        queries.append({"select": "id,amount_paid_inr,payment_status,created_at,user_email,whatsapp", "user_email": f"ilike.{email}"})
    if phone10:
        queries.append({"select": "id,amount_paid_inr,payment_status,created_at,user_email,whatsapp", "whatsapp": f"ilike.*{phone10}*"})

    for q in queries:
        try:
            rows = _sb_get("consultations", q)
        except HTTPException:
            rows = []
        for r in rows:
            rid = r.get("id")
            if rid in seen_ids:
                continue
            seen_ids.add(rid)
            pstat = str(r.get("payment_status") or "").lower()
            amt = int(r.get("amount_paid_inr") or 0)
            if pstat in ("paid", "free_first_order", "confirmed", "approved") or amt > 0:
                prior_count += 1
            created = str(r.get("created_at") or "")
            if pstat == "paid" and amt > 0 and (not created or created >= cutoff_iso):
                annual_spend += amt

    return prior_count, annual_spend


def _evaluate_coupon(coupon_code: str, product_code: str) -> Tuple[bool, int, str]:
    code = re.sub(r"\s+", "", str(coupon_code or "")).upper()
    if not code:
        return False, 0, ""
    rows = _sb_get("coupons", {"select": "*", "code": f"eq.{code}", "limit": "1"})
    if not rows:
        return False, 0, "यह कूपन कोड अमान्य है। / Invalid coupon code."
    c = rows[0]
    if not c.get("is_active", False):
        return False, 0, "यह कूपन अभी बंद है। / This coupon is inactive."
    exp = c.get("expires_at")
    if exp:
        try:
            exp_date = date.fromisoformat(str(exp)[:10])
            if date.today() > exp_date:
                return False, 0, "इस कूपन की अवधि समाप्त हो चुकी है। / Coupon expired."
        except ValueError:
            pass
    max_uses = c.get("max_uses")
    used_count = int(c.get("used_count") or 0)
    if max_uses is not None and used_count >= int(max_uses):
        return False, 0, "इस कूपन की उपयोग सीमा पूरी हो चुकी है। / Coupon usage limit reached."
    scope = str(c.get("product_scope") or "all").strip()
    if scope != "all" and scope != product_code:
        return False, 0, "यह कूपन चुनी गई सेवा पर लागू नहीं है। / Coupon not valid for this service."
    pct = max(0, min(100, int(c.get("discount_pct") or 0)))
    return True, pct, f"{code} लागू ({pct}% छूट) / Applied ({pct}% off)"


def _compute_quote(
    product: Dict[str, Any],
    settings: Dict[str, Any],
    email: str = "",
    phone10: str = "",
    coupon_code: str = "",
) -> Dict[str, Any]:
    mrp = int(product.get("mrp_inr") or 0)
    prod_disc = max(0, min(100, int(product.get("discount_pct") or 0)))
    pay_at_visit = bool(product.get("pay_at_visit", False))
    pcode = str(product.get("code") or "online_q1")

    prior_orders, annual_spend = _get_user_order_history(email, phone10) if (email or phone10) else (0, 0)

    # Loyalty tier
    loyalty_enabled = bool(settings.get("loyalty_enabled", True))
    silver_min = int(settings.get("silver_min_inr") or 500)
    gold_min = int(settings.get("gold_min_inr") or 2000)
    silver_extra = int(settings.get("silver_extra_pct") or 10)
    gold_extra = int(settings.get("gold_extra_pct") or 20)

    tier = "regular"
    tier_hi = "सामान्य सदस्य"
    tier_en = "Member"
    loyalty_extra_pct = 0
    next_tier_hi = str(settings.get("silver_name_hi") or "तारा सदस्य")
    next_tier_en = str(settings.get("silver_name_en") or "Tara Member")
    remaining_next = max(0, silver_min - annual_spend)

    if loyalty_enabled:
        if annual_spend >= gold_min:
            tier = "gold"
            tier_hi = str(settings.get("gold_name_hi") or "नक्षत्र सदस्य")
            tier_en = str(settings.get("gold_name_en") or "Nakshatra Member")
            loyalty_extra_pct = gold_extra
            next_tier_hi = ""
            next_tier_en = ""
            remaining_next = 0
        elif annual_spend >= silver_min:
            tier = "silver"
            tier_hi = str(settings.get("silver_name_hi") or "तारा सदस्य")
            tier_en = str(settings.get("silver_name_en") or "Tara Member")
            loyalty_extra_pct = silver_extra
            next_tier_hi = str(settings.get("gold_name_hi") or "नक्षत्र सदस्य")
            next_tier_en = str(settings.get("gold_name_en") or "Nakshatra Member")
            remaining_next = max(0, gold_min - annual_spend)

    # First Order Free eligibility (applies only to 1-question online consultation)
    fof_enabled = bool(settings.get("first_order_free_enabled", False))
    fof_limit = int(settings.get("first_order_free_limit") or 0)
    fof_used = int(settings.get("first_order_free_used") or 0)
    is_fof = (
        fof_enabled
        and (fof_limit == 0 or fof_used < fof_limit)
        and (not pay_at_visit)
        and pcode == "online_q1"
        and prior_orders == 0
        and bool(email or phone10)
    )

    coupon_valid, coupon_pct, coupon_msg = _evaluate_coupon(coupon_code, pcode) if coupon_code else (False, 0, "")
    applied_coupon = re.sub(r"\s+", "", str(coupon_code or "")).upper() if coupon_valid else ""

    if is_fof:
        base_disc = 100
        after_offer = 0
        loyalty_savings = 0
        final_inr = 0
    elif pay_at_visit:
        base_disc = prod_disc
        after_offer = round(mrp * (100 - base_disc) / 100)
        loyalty_savings = 0
        final_inr = after_offer
    else:
        base_disc = max(prod_disc, coupon_pct)
        after_offer = round(mrp * (100 - base_disc) / 100)
        loyalty_savings = round(after_offer * loyalty_extra_pct / 100) if loyalty_extra_pct > 0 else 0
        final_inr = max(0, after_offer - loyalty_savings)

    return {
        "product_code": pcode,
        "product_name_hi": product.get("name_hi"),
        "product_name_en": product.get("name_en"),
        "max_questions": int(product.get("max_questions") or 1),
        "pay_at_visit": pay_at_visit,
        "mrp_inr": mrp,
        "product_discount_pct": prod_disc,
        "base_discount_pct": base_disc,
        "after_offer_inr": after_offer,
        "coupon_code": applied_coupon,
        "coupon_valid": coupon_valid,
        "coupon_message": coupon_msg,
        "is_first_order_free": is_fof,
        "membership_tier": tier,
        "membership_name_hi": tier_hi,
        "membership_name_en": tier_en,
        "loyalty_extra_pct": loyalty_extra_pct,
        "loyalty_savings_inr": loyalty_savings,
        "annual_spend_inr": annual_spend,
        "next_tier_name_hi": next_tier_hi,
        "next_tier_name_en": next_tier_en,
        "remaining_for_next_inr": remaining_next,
        "final_inr": final_inr,
    }


def _generate_ticket_id(is_f2f: bool) -> str:
    prefix = "F2F" if is_f2f else "KSH"
    day = datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%Y%m%d")
    return f"{prefix}-{day}-{random.randint(1000, 9999)}"


def _increment_coupon_usage(coupon_code: str) -> None:
    if not coupon_code:
        return
    try:
        rows = _sb_get("coupons", {"select": "used_count", "code": f"eq.{coupon_code}", "limit": "1"})
        if rows:
            cur = int(rows[0].get("used_count") or 0)
            _sb_patch("coupons", {"code": f"eq.{coupon_code}"}, {"used_count": cur + 1})
    except Exception:
        pass


def _increment_fof_usage() -> None:
    try:
        rows = _sb_get("site_settings", {"select": "first_order_free_used", "id": "eq.1", "limit": "1"})
        if rows:
            cur = int(rows[0].get("first_order_free_used") or 0)
            _sb_patch("site_settings", {"id": "eq.1"}, {"first_order_free_used": cur + 1})
    except Exception:
        pass


def _dispatch_to_n8n(payload: Dict[str, Any]) -> bool:
    if not N8N_WEBHOOK_URL:
        return False
    try:
        with httpx.Client(timeout=15.0) as client:
            resp = client.post(N8N_WEBHOOK_URL, json=payload)
        return resp.status_code < 400
    except Exception:
        return False


# ── Request Models ────────────────────────────────────────────────────────────

class QuoteRequest(BaseModel):
    product_code: str = Field(..., min_length=1, max_length=60)
    user_email: Optional[str] = ""
    whatsapp: Optional[str] = ""
    coupon_code: Optional[str] = ""


class CreateOrderRequest(BaseModel):
    product_code: str = Field(..., min_length=1, max_length=60)
    user_email: str = Field(..., min_length=3, max_length=160)
    client_name: str = Field(..., min_length=1, max_length=120)
    dob: str = Field(..., min_length=6, max_length=20)
    tob: str = Field(..., min_length=4, max_length=12)
    place: str = Field(..., min_length=2, max_length=160)
    whatsapp: str = Field(..., min_length=10, max_length=20)
    preferred_language: str = Field(default="Hindi", max_length=40)
    topic: str = Field(default="सामान्य परामर्श", max_length=120)
    questions: List[str] = Field(default_factory=list)
    opd_slot: Optional[str] = ""
    coupon_code: Optional[str] = ""
    partner_name: Optional[str] = ""
    partner_dob: Optional[str] = ""
    partner_tob: Optional[str] = ""
    partner_place: Optional[str] = ""


class VerifyPaymentRequest(BaseModel):
    checkout_token: str = Field(..., min_length=10)
    razorpay_order_id: str = Field(..., min_length=5)
    razorpay_payment_id: str = Field(..., min_length=5)
    razorpay_signature: str = Field(..., min_length=10)


# ── Endpoints ─────────────────────────────────────────────────────────────────

@commerce_router.get("/api/catalog")
def get_catalog():
    """Returns active products, site settings (First Order Free + Loyalty), and public Razorpay Key ID."""
    products = _sb_get("products", {"select": "*", "order": "sort_order.asc"})
    settings = _load_settings()
    return {
        "status": "ok",
        "products": [p for p in products if p.get("is_active", False)],
        "all_products_count": len(products),
        "settings": settings,
        "razorpay_key_id": RAZORPAY_KEY_ID,
    }


@commerce_router.post("/api/pricing/quote")
def pricing_quote(req: QuoteRequest):
    """Computes authoritative server-side price including product discount, coupon, First Order Free, and Loyalty tier."""
    product = _load_product(req.product_code)
    settings = _load_settings()
    phone10 = ""
    if req.whatsapp:
        try:
            phone10 = normalize_indian_mobile(req.whatsapp)
        except ValueError:
            phone10 = ""
    quote = _compute_quote(
        product=product,
        settings=settings,
        email=(req.user_email or "").strip().lower(),
        phone10=phone10,
        coupon_code=(req.coupon_code or "").strip(),
    )
    return {"status": "ok", "quote": quote}


@commerce_router.post("/api/orders/create")
def create_order(req: CreateOrderRequest):
    """
    Validates mobile + computes server-side price.
    - If Face-to-Face (pay at visit) or ₹0 (First Order Free / 100% coupon):
      generates Ticket ID immediately and dispatches clean JSON to n8n Workflow A.
    - If paid online (> ₹0): creates Razorpay Order and returns checkout_token for same-page Razorpay Popup.
    """
    try:
        phone10 = normalize_indian_mobile(req.whatsapp)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    email = req.user_email.strip().lower()
    product = _load_product(req.product_code)
    settings = _load_settings()
    quote = _compute_quote(
        product=product,
        settings=settings,
        email=email,
        phone10=phone10,
        coupon_code=(req.coupon_code or "").strip(),
    )

    clean_qs = [q.strip() for q in req.questions if q and q.strip()]
    is_f2f = product.get("form_type") == "face_to_face" or bool(product.get("pay_at_visit", False))
    if not is_f2f and not clean_qs:
        raise HTTPException(status_code=400, detail="कृपया कम से कम 1 प्रश्न लिखें। / Please enter at least 1 question.")

    if len(clean_qs) > 1:
        formatted_q = "\n".join([f"Q{i + 1}: {q}" for i, q in enumerate(clean_qs)])
    elif len(clean_qs) == 1:
        formatted_q = clean_qs[0]
    else:
        formatted_q = "प्रत्यक्ष भेंट के समय चर्चा की जाएगी"

    if is_f2f and req.opd_slot:
        formatted_q = f"{formatted_q} (प्रत्यक्ष भेंट स्लॉट: {req.opd_slot})"

    lang_norm = (
        "Hindi" if req.preferred_language in ("हिंदी", "Hindi")
        else ("Gujarati" if req.preferred_language in ("ગુજરાતી", "Gujarati") else req.preferred_language)
    )

    base_order_data = {
        "user_email": email,
        "client_name": req.client_name.strip(),
        "dob": req.dob.strip(),
        "tob": req.tob.strip()[:5],
        "place": req.place.strip(),
        "whatsapp": f"+91{phone10}",
        "preferred_language": lang_norm,
        "topic": req.topic.strip() or "सामान्य परामर्श",
        "mode": product.get("name_hi") or ("प्रत्यक्ष भेंट (30 मिनट)" if is_f2f else "ऑनलाइन / WhatsApp"),
        "product_code": product["code"],
        "question_count": max(1, len(clean_qs)),
        "formatted_question": formatted_q,
        "partner_name": (req.partner_name or "").strip(),
        "partner_dob": (req.partner_dob or "").strip(),
        "partner_tob": (req.partner_tob or "").strip()[:5],
        "partner_place": (req.partner_place or "").strip(),
        "quote": quote,
        "is_f2f": is_f2f,
    }

    # Branch A: Face-to-Face (pay at visit) OR ₹0 (First Order Free / 100% coupon)
    if is_f2f or quote["final_inr"] == 0:
        ticket_id = _generate_ticket_id(is_f2f)
        pay_status = "pay_at_visit" if is_f2f else ("free_first_order" if quote["is_first_order_free"] else "paid")

        if quote["is_first_order_free"]:
            _increment_fof_usage()
        if quote["coupon_code"]:
            _increment_coupon_usage(quote["coupon_code"])

        n8n_payload = {
            "Ticket_ID": ticket_id,
            "Client_Name": base_order_data["client_name"],
            "Birth_Date": base_order_data["dob"],
            "Birth_Time": base_order_data["tob"],
            "Birth_Place": base_order_data["place"],
            "Client_Phone": base_order_data["whatsapp"],
            "Client_Email": email,
            "Preferred_Language": lang_norm,
            "Client_Question": formatted_q,
            "Question_Count": base_order_data["question_count"],
            "Product_Code": product["code"],
            "Mode": base_order_data["mode"],
            "Topic": base_order_data["topic"],
            "MRP_INR": quote["mrp_inr"],
            "Discount_Applied_Pct": quote["base_discount_pct"],
            "Coupon_Code": quote["coupon_code"],
            "Membership_Tier": quote["membership_tier"],
            "Amount_Paid_INR": 0,
            "Payment_Status": pay_status,
            "Source": "website",
        }
        dispatched = _dispatch_to_n8n(n8n_payload)
        return {
            "status": "confirmed",
            "requires_payment": False,
            "ticket_id": ticket_id,
            "amount_inr": quote["final_inr"],
            "payment_status": pay_status,
            "dispatched": dispatched,
            "quote": quote,
        }

    # Branch B: Paid Online Order -> Create Razorpay Order server-side
    if not RAZORPAY_KEY_ID or not RAZORPAY_KEY_SECRET:
        raise HTTPException(
            status_code=503,
            detail="Razorpay लाइव चेकआउट सेटअप बाकी है (Render Environment में RAZORPAY_KEY_ID और RAZORPAY_KEY_SECRET जोड़ें)।",
        )

    amount_paise = int(quote["final_inr"]) * 100
    receipt_ref = f"ksh_{int(time.time())}_{random.randint(100, 999)}"
    rzp_body = {
        "amount": amount_paise,
        "currency": "INR",
        "receipt": receipt_ref,
        "notes": {
            "product_code": product["code"],
            "client_name": base_order_data["client_name"][:80],
            "user_email": email[:80],
            "whatsapp": base_order_data["whatsapp"],
        },
    }
    with httpx.Client(timeout=20.0) as client:
        r = client.post(
            "https://api.razorpay.com/v1/orders",
            auth=(RAZORPAY_KEY_ID, RAZORPAY_KEY_SECRET),
            json=rzp_body,
        )
    if r.status_code >= 400:
        raise HTTPException(status_code=502, detail=f"Razorpay order creation failed ({r.status_code}).")
    rzp_order = r.json()
    rzp_order_id = rzp_order.get("id")

    token_payload = {
        "ts": time.time(),
        "razorpay_order_id": rzp_order_id,
        "amount_inr": quote["final_inr"],
        "order_data": base_order_data,
    }
    checkout_token = _sign_token(token_payload)

    return {
        "status": "order_created",
        "requires_payment": True,
        "razorpay_key_id": RAZORPAY_KEY_ID,
        "razorpay_order_id": rzp_order_id,
        "amount_paise": amount_paise,
        "amount_inr": quote["final_inr"],
        "checkout_token": checkout_token,
        "prefill": {
            "name": base_order_data["client_name"],
            "email": email,
            "contact": base_order_data["whatsapp"],
        },
        "quote": quote,
    }


@commerce_router.post("/api/orders/verify-payment")
def verify_payment(req: VerifyPaymentRequest):
    """
    Verifies Razorpay HMAC-SHA256 payment signature server-side.
    ONLY AFTER verified payment: generates official Order ID (KSH-...) and dispatches clean JSON to n8n Workflow A.
    """
    if not RAZORPAY_KEY_SECRET:
        raise HTTPException(status_code=503, detail="RAZORPAY_KEY_SECRET not configured.")

    token_data = _verify_token(req.checkout_token)
    if token_data.get("razorpay_order_id") != req.razorpay_order_id:
        raise HTTPException(status_code=400, detail="Order ID mismatch.")

    msg = f"{req.razorpay_order_id}|{req.razorpay_payment_id}".encode("utf-8")
    expected_sig = hmac.new(RAZORPAY_KEY_SECRET.encode("utf-8"), msg, hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected_sig, req.razorpay_signature):
        raise HTTPException(status_code=400, detail="Payment signature verification failed.")

    od = token_data["order_data"]
    quote = od["quote"]
    ticket_id = _generate_ticket_id(False)

    if quote.get("coupon_code"):
        _increment_coupon_usage(quote["coupon_code"])

    n8n_payload = {
        "Ticket_ID": ticket_id,
        "Client_Name": od["client_name"],
        "Birth_Date": od["dob"],
        "Birth_Time": od["tob"],
        "Birth_Place": od["place"],
        "Client_Phone": od["whatsapp"],
        "Client_Email": od["user_email"],
        "Preferred_Language": od["preferred_language"],
        "Client_Question": od["formatted_question"],
        "Question_Count": od["question_count"],
        "Product_Code": od["product_code"],
        "Mode": od["mode"],
        "Topic": od["topic"],
        "MRP_INR": quote["mrp_inr"],
        "Discount_Applied_Pct": quote["base_discount_pct"],
        "Coupon_Code": quote.get("coupon_code") or "",
        "Membership_Tier": quote.get("membership_tier") or "regular",
        "Amount_Paid_INR": int(token_data["amount_inr"]),
        "Payment_Status": "paid",
        "Razorpay_Order_ID": req.razorpay_order_id,
        "Razorpay_Payment_ID": req.razorpay_payment_id,
        "Source": "website",
    }
    dispatched = _dispatch_to_n8n(n8n_payload)

    return {
        "status": "paid",
        "ticket_id": ticket_id,
        "amount_paid_inr": int(token_data["amount_inr"]),
        "razorpay_payment_id": req.razorpay_payment_id,
        "dispatched": dispatched,
        "quote": quote,
    }
