#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
알뜰폰 다중 사이트 일일 통합 수집 스크립트 (rejoice.kr/mvno-live)

공개(비로그인) 요금제 목록만 순차적으로 예의 있게 수집해 mvno-live/data.json 을 만든다.
  - 모요    : 공개 요금제 검색 API (POST, 비로그인)
  - 폰비    : 공개 요금제 목록 API (GET, 비로그인)
  - 세모통  : 공개 요금제 목록 페이지 + 목록 조회 AJAX (비로그인)
  - 아정당  : 기존 월별 대시보드 https://mvno.rejoice.kr/data.json 참조
  - 알뜰폰허브(KAIT) : 해외 IP 접속 차단(Web Page Blocked)으로 자동 수집 불가 → 상태만 기록

표준 라이브러리만 사용한다. 개인정보는 수집·저장하지 않는다.
실행: python3 mvno-live/collect.py
"""
import http.cookiejar
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
OUT_PATH = HERE / "data.json"
KST = timezone(timedelta(hours=9))

# 사이트 예절: Pickle 표기는 쓰지 않고, 요청 사이 0.8~1초 간격을 둔다.
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
DELAY = 0.9

BUCKETS = ["초특가", "7~10GB", "15GB", "71GB", "100GB이상", "기타"]
DURATIONS = ["7개월", "12개월", "24개월", "평생", "기타"]
NETWORKS = ["SKT", "KT", "LG U+"]
SPEEDS = ["LTE", "5G"]
SUPER_CHEAP_LIMIT = 2600  # 초특가 기준(원) — 아정당 엑셀의 초특가 요금제 최고가와 동일

SOURCE_META = {
    "moyo": {"name": "모요", "url": "https://www.moyoplan.com/plans"},
    "mvnohub": {"name": "알뜰폰허브", "url": "https://www.mvnohub.kr/product/products.do"},
    "phoneb": {"name": "폰비", "url": "https://www.phoneb.co.kr/plans"},
    "smtong": {"name": "세모통", "url": "https://www.smtong.co.kr/pbm/plan/planList/mvno"},
    "ajd": {"name": "아정당", "url": "https://mvno.rejoice.kr/"},
}
SOURCE_ORDER = ["moyo", "mvnohub", "phoneb", "smtong", "ajd"]


# ----------------------------------------------------------------------------- helpers
def now_iso():
    return datetime.now(KST).replace(microsecond=0).isoformat()


def http_request(url, data=None, headers=None, opener=None, timeout=45, method=None):
    h = {"User-Agent": UA, "Accept-Language": "ko-KR,ko;q=0.9"}
    if headers:
        h.update(headers)
    req = urllib.request.Request(url, data=data, headers=h,
                                 method=method or ("POST" if data is not None else "GET"))
    fn = opener.open if opener else urllib.request.urlopen
    with fn(req, timeout=timeout) as resp:
        return resp.read()


def to_int(v):
    if v is None:
        return None
    try:
        return int(round(float(v)))
    except (TypeError, ValueError):
        return None


def fmt_num(x):
    """숫자 -> '15', '4.5', '0.5' 형태의 짧은 문자열."""
    if x is None:
        return ""
    f = float(x)
    if f == int(f):
        return str(int(f))
    return ("%.2f" % f).rstrip("0").rstrip(".")


def qos_label(kbps, base=1000.0):
    """kbps 숫자 -> '1Mbps' / '400Kbps' 같은 표기. 0 이하/없음은 ''.
    모요는 1000 기준(1000=1Mbps), 세모통은 1024 기준(1024=1Mbps)."""
    if kbps is None:
        return ""
    try:
        k = float(kbps)
    except (TypeError, ValueError):
        return ""
    if k <= 0:
        return ""
    if k >= 1000:
        return fmt_num(round(k / base, 2)) + "Mbps"
    return "%dKbps" % int(round(k))


def mbps_label(mbps):
    """Mbps 숫자 -> '3Mbps' / 0.4 -> '400Kbps'. 0 이하/없음은 ''."""
    if mbps is None:
        return ""
    try:
        m = float(mbps)
    except (TypeError, ValueError):
        return ""
    if m <= 0:
        return ""
    if m >= 1:
        return fmt_num(m) + "Mbps"
    return "%dKbps" % int(round(m * 1000))


def data_bucket_from_gb(total_gb, unlimited, promo_price):
    if promo_price is not None and promo_price <= SUPER_CHEAP_LIMIT:
        return "초특가"
    if unlimited:
        return "100GB이상"
    if total_gb is None:
        return "기타"
    if total_gb >= 100:
        return "100GB이상"
    if total_gb >= 31:
        return "71GB"
    if total_gb >= 11:
        return "15GB"
    if total_gb >= 5:
        return "7~10GB"
    return "기타"


def duration_bucket(promo_months, is_lifetime):
    if is_lifetime:
        return "평생"
    if promo_months == 7:
        return "7개월"
    if promo_months == 12:
        return "12개월"
    if promo_months == 24:
        return "24개월"
    return "기타"


def calc_totals(promo_price, promo_months, after_price, is_lifetime):
    """12·24개월 총액(원). 평생 요금제는 할인가가 계속 유지되는 것으로 계산."""
    if promo_price is None:
        return None, None
    if is_lifetime:
        return promo_price * 12, promo_price * 24
    pm = promo_months or 0
    ap = after_price if after_price is not None else promo_price
    t12 = promo_price * min(pm, 12) + ap * max(0, 12 - min(pm, 12))
    t24 = promo_price * min(pm, 24) + ap * max(0, 24 - min(pm, 24))
    return int(t12), int(t24)


def trim_text(s, limit=700):
    if not s:
        return ""
    s = re.sub(r"\s*\n\s*", " · ", str(s))
    s = re.sub(r"\s{2,}", " ", s).strip(" ·")
    if len(s) > limit:
        s = s[: limit - 1].rstrip() + "…"
    return s


def norm_network(mno):
    mapping = {"SKT": "SKT", "KT": "KT", "LGU": "LG U+", "LGU+": "LG U+", "LG U+": "LG U+"}
    return mapping.get((mno or "").strip(), (mno or "").strip())


def norm_gen(v):
    v = (v or "").strip().upper()
    return "5G" if "5G" in v else "LTE"


# ----------------------------------------------------------------------------- 데이터 쉐어링/테더링
# 원천마다 표현이 달라서 "원천이 말한 의미 그대로"를 짧은 표시 문자열로 옮긴다.
# sharing_status: 가능 / 문의 / 불가 / 미표기 (화면의 '데이터쉐어링' 필터용)
SHARE_KW_RX = r"(?:데이터\s*쉐어링|데이터\s*함께\s*쓰기|함께\s*쓰기|쉐어링|테더링|핫스팟|데이터\s*공유)"
SHARE_KW_ANY_RX = re.compile(SHARE_KW_RX)


def _share_kw_label(kw):
    k = re.sub(r"\s+", "", kw or "")
    if "함께" in k:
        return "함께쓰기"
    if "테더링" in k:
        return "테더링"
    if "핫스팟" in k:
        return "핫스팟"
    if "공유" in k:
        return "데이터 공유"
    return "쉐어링"


def _gb_unit_text(val, unit):
    try:
        v = float(val)
    except (TypeError, ValueError):
        return ""
    u = (unit or "").upper()
    if u == "MB" and v >= 1024:
        return fmt_num(round(v / 1024.0, 2)) + "GB"
    return fmt_num(v) + u


def extract_sharing_text(*texts):
    """요금제명·혜택 문구에 적힌 쉐어링/테더링/핫스팟/함께쓰기 정보를 뽑는다.
    반환: (표시 문자열, sharing_status) 또는 None."""
    text = " · ".join(str(t or "") for t in texts if t)
    text = re.sub(r"\s+", " ", text)
    if not text or not SHARE_KW_ANY_RX.search(text):
        return None
    # 1) 키워드 뒤 용량: '테더링 15GB', '데이터 쉐어링 최대 30GB'
    m = re.search("(" + SHARE_KW_RX + r")\s*(?:[:：]|은|는|이|가|도)?\s*(?:최대\s*)?(\d+(?:\.\d+)?)\s*(GB|MB)", text, re.I)
    if m:
        return "%s %s" % (_share_kw_label(m.group(1)), _gb_unit_text(m.group(2), m.group(3))), "가능"
    # 2) 용량 뒤 키워드: '15GB까지 테더링'
    m = re.search(r"(\d+(?:\.\d+)?)\s*(GB|MB)\s*(?:까지)?\s*(?:이용\s*)?(?:가능한\s*)?(" + SHARE_KW_RX + r")", text, re.I)
    if m:
        return "%s %s" % (_share_kw_label(m.group(3)), _gb_unit_text(m.group(1), m.group(2))), "가능"
    # 3) 가능 문구: '데이터 쉐어링 1회선 무료로 사용 가능', '테더링 무료'
    m = re.search(r"(" + SHARE_KW_RX + r")\s*(\d+\s*회선)?\s*(무료|지원|가능|제공)", text)
    if m:
        label = _share_kw_label(m.group(1))
        word = m.group(3)
        if m.group(2):
            return "%s %s %s" % (label, re.sub(r"\s+", "", m.group(2)), word), "가능"
        return "%s %s" % (label, word), "가능"
    # 4) 불가 문구: '테더링 불가', '쉐어링 미지원'
    if re.search(SHARE_KW_RX + r"\s*(?:은|는|이|가|도)?\s*(?:불가|미지원|미제공|제한)", text):
        return "불가", "불가"
    return None


def combine_sharing_status(*states):
    if "가능" in states:
        return "가능"
    if "문의" in states:
        return "문의"
    if "불가" in states:
        return "불가"
    return "미표기"


def combine_sharing_text(t_lab, s_lab, t_name="핫스팟", s_name="쉐어링"):
    """핫스팟(테더링)과 쉐어링 두 값을 짧은 한 줄로 합친다."""
    t_lab = (t_lab or "").strip()
    s_lab = (s_lab or "").strip()
    if t_lab and s_lab:
        if t_lab == s_lab:
            return "%s·%s %s" % (t_name, s_name, t_lab)
        return "%s %s · %s %s" % (t_name, t_lab, s_name, s_lab)
    if t_lab:
        return "%s %s" % (t_name, t_lab)
    if s_lab:
        return "%s %s" % (s_name, s_lab)
    return "미표기"


def moyo_sharing_label(status, gb, daily):
    """모요 feature 의 tetheringStatus / sharingDataSupportStatus 원천 값을 화면 문구로.
    (모요 요금제 상세 '지원 서비스' 탭에서 확인한 표기 그대로)"""
    st = (status or "").upper()
    if st == "IN_OFFER":
        return "데이터 제공량 내"
    if st == "PROVIDED_MONTHLY":
        parts = []
        try:
            g = float(gb or 0)
        except (TypeError, ValueError):
            g = 0.0
        try:
            d = float(daily or 0)
        except (TypeError, ValueError):
            d = 0.0
        if g > 0:
            parts.append("월 %sGB" % fmt_num(g))
        if d > 0:
            parts.append("일 %sGB" % fmt_num(d))
        return " + ".join(parts) if parts else "제공"
    if st == "CONTACT_OPERATOR":
        return "통신사 문의"
    if st == "NOT_PROVIDED":
        return "미제공"
    return ""


def moyo_sharing_state(status):
    st = (status or "").upper()
    if st in ("IN_OFFER", "PROVIDED_MONTHLY"):
        return "가능"
    if st == "CONTACT_OPERATOR":
        return "문의"
    if st == "NOT_PROVIDED":
        return "불가"
    return "미표기"


def moyo_sharing(feature):
    f = feature or {}
    ts = f.get("tetheringStatus")
    ss = f.get("sharingDataSupportStatus")
    t_lab = moyo_sharing_label(ts, f.get("tetheringDataGb"), f.get("tetheringDailyDataGb"))
    s_lab = moyo_sharing_label(ss, f.get("sharingDataGb"), f.get("sharingDailyDataGb"))
    t_state = moyo_sharing_state(ts) if t_lab else "미표기"
    s_state = moyo_sharing_state(ss) if s_lab else "미표기"
    text = combine_sharing_text(t_lab, s_lab)
    state = combine_sharing_status(t_state, s_state)
    info_parts = []
    if t_lab:
        info_parts.append("모바일 핫스팟: " + t_lab)
    if s_lab:
        info_parts.append("데이터 쉐어링: " + s_lab)
    info = " · ".join(info_parts)
    return text, state, info


def phoneb_hotspot(p):
    """폰비 hotspot* 필드 → (표시 문구, 상태). 상세 페이지 표기 기준."""
    def f(v):
        if v is None:
            return None
        try:
            return float(v)
        except (TypeError, ValueError):
            return None
    amt = f(p.get("hotspotAmount"))
    mon = f(p.get("hotspotMonthlyAmount"))
    day = f(p.get("hotspotDailyAmount"))
    if amt is None and mon is None and day is None:
        return "통신사 문의", "문의"
    mon_v = mon if mon is not None else (amt or 0.0)
    day_v = day or 0.0
    if (amt or 0.0) <= 0 and mon_v <= 0 and day_v <= 0:
        return "미지원", "불가"
    parts = []
    if mon_v > 0:
        parts.append("월 %sGB" % fmt_num(mon_v))
    if day_v > 0:
        parts.append("일 %sGB" % fmt_num(day_v))
    return (" + ".join(parts) if parts else "가능"), "가능"


def phoneb_sharing(p):
    h_lab, h_state = phoneb_hotspot(p)
    ds = p.get("dataSharing")
    if ds == 1:
        s_lab, s_state = "지원", "가능"
    elif ds == 0:
        s_lab, s_state = "미지원", "불가"
    else:
        s_lab, s_state = "", "미표기"
    text = combine_sharing_text(h_lab, s_lab)
    state = combine_sharing_status(h_state, s_state)
    info_parts = ["모바일 핫스팟: " + h_lab]
    if s_lab:
        info_parts.append("데이터 쉐어링: " + s_lab)
    return text, state, " · ".join(info_parts)


def make_plan(**kw):
    """통합 스키마 필드를 빠짐없이 채운다(누락 시 None/빈 값)."""
    base = {
        "id": "", "source": "", "source_name": "", "carrier": "", "network": "",
        "gen": "", "plan_name": "", "data_text": "", "data_bucket": "기타",
        "data_unlimited": "정량만", "voice": "", "voice_unlimited": False, "sms": "",
        "promo_price": None, "promo_months": 0, "is_lifetime": False, "after_price": None,
        "total_12m": None, "total_24m": None, "is_payback_price": False,
        "benefit_price": None, "benefit_text": "", "usim_info": "", "esim_info": "",
        "data_sharing": "미표기", "sharing_status": "미표기", "tethering_info": "",
        "detail_url": "",
    }
    base.update(kw)
    base["duration"] = duration_bucket(base["promo_months"], base["is_lifetime"])
    return base


# ----------------------------------------------------------------------------- 모요
def collect_moyo():
    plans = []
    page = 0
    total_pages = None
    total_count = None
    while True:
        body = json.dumps({
            "sort": "RECOMMEND", "applyPerceivedFee": True,
            "page": {"page": page, "size": 200},
            "filters": {
                "planIds": [], "operatorIds": [], "mno": [], "net": [],
                "additionalFeatures": [], "allowedRegisterTypes": [], "specialGroupName": [],
                "data": {"ranges": [{"min": 0, "max": 0}], "includeUnlimited": True},
            },
        }).encode("utf-8")
        raw = http_request(
            "https://api.moyoplan.com/core/api/v2/mobile-plans/search", data=body,
            headers={"Content-Type": "application/json", "Accept": "application/json",
                     "Origin": "https://www.moyoplan.com", "Referer": "https://www.moyoplan.com/plans"})
        d = json.loads(raw.decode("utf-8"))
        items = d.get("data") or []
        pg = d.get("pagination") or {}
        total_pages = pg.get("totalPage") or total_pages
        total_count = pg.get("totalCount") or total_count
        for item in items:
            p = map_moyo(item)
            if p:
                plans.append(p)
        page += 1
        if not items or (total_pages and page >= total_pages) or page > 60:
            break
        time.sleep(DELAY)
    return plans, "공개 요금제 목록 API(비로그인) %d페이지 수집 · 페이백 포함 체감가는 별도 배지로 구분" % page


def map_moyo(item):
    mp = item.get("mobilePlan") or {}
    u = item.get("ubl") or {}
    if mp.get("id") is None:
        return None
    fee = mp.get("fee") or {}
    phases = fee.get("feePhases") or {}
    nominal = phases.get("nominal") or []
    perceived = phases.get("perceived") or []
    spec = mp.get("spec") or {}
    dd = spec.get("data") or {}
    op = item.get("operator") or {}

    mno = mp.get("mno") or u.get("mno")
    gen = norm_gen(mp.get("network") or u.get("network"))
    carrier = op.get("brandName") or u.get("brandName") or ""

    # ---- 데이터
    unlimited = bool(dd.get("unlimited"))
    basic = dd.get("basicDataGb")
    daily = dd.get("dailyDataGb")
    basic = float(basic) if basic is not None and basic > 0 else 0.0
    daily = float(daily) if daily is not None and daily > 0 else 0.0
    ql = qos_label(dd.get("qosKbps"))
    if unlimited:
        data_text = "데이터 무제한"
        total_gb = None
        data_unlim = "무제한"
    else:
        parts = []
        if basic > 0:
            parts.append("월 %sGB" % fmt_num(basic))
        if daily > 0:
            parts.append("매일 %sGB" % fmt_num(daily))
        if not parts:
            parts.append("데이터 없음")
        data_text = " + ".join(parts)
        if ql:
            data_text += " + " + ql
        total_gb = basic + daily * 30 if daily > 0 else basic
        data_unlim = ql if ql else "정량만"

    # ---- 통화/문자
    vm = spec.get("voiceMinute")
    vu = bool(spec.get("voiceUnlimited")) or (vm is not None and vm < 0)
    if vu:
        voice = "무제한"
    elif vm is None:
        voice = ""
    elif int(vm) <= 0:
        voice = "통화 없음"
    else:
        voice = "%d분" % int(vm)
    mc = spec.get("messageCount")
    mu = bool(spec.get("messageUnlimited")) or (mc is not None and mc < 0)
    if mu:
        sms = "무제한"
    elif mc is None:
        sms = ""
    elif int(mc) <= 0:
        sms = "문자 없음"
    else:
        sms = "%d건" % int(mc)

    # ---- 요금
    if u.get("lowestFee") is not None:
        promo = to_int(u.get("lowestFee"))
    elif nominal:
        promo = to_int(min(p["nominalFee"] for p in nominal))
    else:
        promo = to_int(fee.get("baseFee"))
    after = to_int(u.get("postFee")) if u.get("postFee") is not None else promo
    dp = to_int(u.get("discountPeriod")) or 0
    is_lifetime = (dp == 0) or (promo is not None and after == promo)
    promo_months = 0 if is_lifetime else dp
    if is_lifetime:
        after = promo
    totals = fee.get("totalFees") or {}
    nom = totals.get("nominal") or {}
    total_12m = to_int(nom.get("months12"))
    total_24m = to_int(nom.get("months24"))
    if total_12m is None or total_24m is None:
        total_12m, total_24m = calc_totals(promo, promo_months, after, is_lifetime)

    # ---- 페이백(체감가)
    paybacks = [pb for ph in perceived for pb in (ph.get("paybacks") or [])]
    is_payback = bool(paybacks)
    benefit_price = None
    if is_payback:
        cand = [to_int(ph.get("perceivedFee")) for ph in perceived
                if ph.get("paybacks") and ph.get("perceivedFee") is not None]
        if cand:
            benefit_price = min(c for c in cand if c is not None)

    # ---- 혜택 문구
    gift_titles = []
    for g in ((item.get("gift") or {}).get("giftGroups") or []):
        t = (g.get("title") or "").strip()
        if t and t not in gift_titles:
            gift_titles.append(t)
    benefit_text = trim_text(" · ".join(gift_titles))
    if is_payback and benefit_price is not None:
        pb_line = "페이백 반영 체감가 월 %s원~ (실제 청구는 할인가 기준)" % f"{benefit_price:,}"
        benefit_text = trim_text(pb_line + (" · " + benefit_text if benefit_text else ""))
    elif is_payback:
        benefit_text = trim_text(("페이백 반영 체감가 있음 · " + benefit_text).strip(" ·"))

    # ---- 데이터 쉐어링/테더링 (모요 목록 API의 feature 필드)
    data_sharing, sharing_status, tethering_info = moyo_sharing(mp.get("feature"))
    if sharing_status == "미표기":
        ext = extract_sharing_text(mp.get("name"), benefit_text)
        if ext:
            data_sharing, sharing_status = ext
            tethering_info = "요금제 문구에서 추출: " + ext[0]

    return make_plan(
        id="moyo-%s" % mp.get("id"), source="moyo", source_name="모요",
        carrier=carrier, network=norm_network(mno), gen=gen, plan_name=(mp.get("name") or "").strip(),
        data_text=data_text, data_bucket=data_bucket_from_gb(total_gb, unlimited, promo),
        data_unlimited=data_unlim, voice=voice, voice_unlimited=vu, sms=sms,
        promo_price=promo, promo_months=promo_months, is_lifetime=is_lifetime, after_price=after,
        total_12m=total_12m, total_24m=total_24m, is_payback_price=is_payback,
        benefit_price=benefit_price, benefit_text=benefit_text, usim_info="", esim_info="",
        data_sharing=data_sharing, sharing_status=sharing_status, tethering_info=tethering_info,
        detail_url="https://www.moyoplan.com/plans/%s" % mp.get("id"),
    )


# ----------------------------------------------------------------------------- 폰비
def collect_phoneb():
    plans = []
    page = 1
    while True:
        raw = http_request(
            "https://www.phoneb.co.kr/api/v2/plans?page=%d&items-per-page=500" % page,
            headers={"Accept": "application/json", "Referer": "https://www.phoneb.co.kr/plans"})
        result = json.loads(raw.decode("utf-8")).get("result") or {}
        items = result.get("plans") or []
        for it in items:
            p = map_phoneb(it)
            if p:
                plans.append(p)
        po = result.get("pageObject") or {}
        total_pages = po.get("totalPage") or 1
        if page >= total_pages or not items or page > 40:
            break
        page += 1
        time.sleep(DELAY)
    return plans, "공개 요금제 목록 API(비로그인) %d페이지 전체 수집" % page


def phoneb_chip_value(avail, price):
    """폰비 유심 제공 코드: 1=가능(가격), 2=통신사 문의, 0=미지원."""
    if avail == 1:
        p = to_int(price)
        if p and p > 0:
            return "%s원" % f"{p:,}"
        return "무료"
    if avail == 2:
        return "통신사 문의"
    return ""


def map_phoneb(p):
    if p.get("planId") is None:
        return None
    total = p.get("totalData")
    monthly = p.get("monthlyData")
    daily = p.get("dailyData")
    speed = p.get("postExhaustedDataSpeed")
    unlimited = total is not None and float(total) >= 999999
    ql = "" if unlimited else mbps_label(speed)
    if unlimited:
        data_text = "데이터 무제한"
        total_gb = None
        data_unlim = "무제한"
    else:
        parts = []
        if daily and float(daily) > 0:
            if monthly and float(monthly) > 0:
                parts.append("월 %sGB" % fmt_num(monthly))
            parts.append("매일 %sGB" % fmt_num(daily))
        elif total and float(total) > 0:
            parts.append("월 %sGB" % fmt_num(total))
        else:
            parts.append("데이터 없음")
        data_text = " + ".join(parts)
        if ql:
            data_text += " + " + ql
        total_gb = float(total) if total and float(total) > 0 else 0.0
        data_unlim = ql if ql else "정량만"

    v = p.get("voice")
    vu = bool(p.get("voiceUnlimited")) or (v is not None and float(v) >= 999999)
    if vu:
        voice = "무제한"
    elif v is None:
        voice = ""
    elif float(v) <= 0:
        voice = "통화 없음"
    else:
        voice = "%d분" % int(v)
    s = p.get("sms")
    if s is not None and float(s) >= 999999:
        sms = "무제한"
    elif s is None:
        sms = ""
    elif float(s) <= 0:
        sms = "문자 없음"
    else:
        sms = "%d건" % int(s)

    promo = to_int(p.get("discountedPrice"))
    orig = to_int(p.get("originalPrice"))
    dp = to_int(p.get("discountPeriod")) or 0
    if dp == 999999 or dp == 0:
        is_lifetime = True
        promo_months = 0
        after = promo
    else:
        is_lifetime = False
        promo_months = dp
        after = orig if orig is not None else promo
        if after is not None and promo is not None and after < promo:
            after = promo

    total_12m = to_int(p.get("accumulatedPrice"))
    if total_12m is None:
        total_12m, _ = calc_totals(promo, promo_months, after, is_lifetime)
    _, total_24m = calc_totals(promo, promo_months, after, is_lifetime)

    final_price = to_int(p.get("finalPrice"))
    is_payback = final_price is not None and promo is not None and final_price < promo
    benefit_price = final_price if is_payback else None

    gift_titles = []
    for g in (p.get("gifts") or []):
        t = (g.get("giftTitle") or "").strip()
        if t and t not in gift_titles:
            gift_titles.append(t)
    parts = []
    if is_payback:
        parts.append("현금성 혜택 반영 체감가 월 %s원 (총 혜택 %s원)" % (
            f"{benefit_price:,}", f"{to_int(p.get('totalBenefit')) or 0:,}"))
    parts.extend(gift_titles[:8])
    benefit_text = trim_text(" · ".join(parts))

    usim_v = phoneb_chip_value(p.get("usimAvailable"), p.get("usimPrice"))
    nfc_v = phoneb_chip_value(p.get("nfcAvailable"), p.get("nfcPrice"))
    esim_v = phoneb_chip_value(p.get("esimAvailable"), p.get("esimPrice"))
    usim_parts = []
    if usim_v:
        usim_parts.append("일반유심 " + usim_v)
    if nfc_v:
        usim_parts.append("NFC " + nfc_v)
    esim_info = ("eSIM " + esim_v) if esim_v else ""

    # ---- 데이터 쉐어링/테더링 (폰비 목록 API의 hotspot* · dataSharing 필드)
    data_sharing, sharing_status, tethering_info = phoneb_sharing(p)

    return make_plan(
        id="phoneb-%s" % p.get("planId"), source="phoneb", source_name="폰비",
        carrier=(p.get("carrier") or "").strip(), network=norm_network(p.get("parentCarrier")),
        gen=norm_gen(p.get("network")), plan_name=(p.get("planTitle") or "").strip(),
        data_text=data_text, data_bucket=data_bucket_from_gb(total_gb, unlimited, promo),
        data_unlimited=data_unlim, voice=voice, voice_unlimited=vu, sms=sms,
        promo_price=promo, promo_months=promo_months, is_lifetime=is_lifetime, after_price=after,
        total_12m=total_12m, total_24m=total_24m, is_payback_price=is_payback,
        benefit_price=benefit_price, benefit_text=benefit_text,
        usim_info=" · ".join(usim_parts), esim_info=esim_info,
        data_sharing=data_sharing, sharing_status=sharing_status, tethering_info=tethering_info,
        detail_url="https://www.phoneb.co.kr/detail/%s" % p.get("planId"),
    )


# ----------------------------------------------------------------------------- 세모통
def collect_smtong():
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    list_url = "https://www.smtong.co.kr/pbm/plan/planList/mvno"
    html = http_request(list_url, opener=opener).decode("utf-8", "replace")
    m = re.search(r'name="_csrf"\s+content="([^"]+)"', html)
    if not m:
        raise RuntimeError("세모통 페이지에서 CSRF 토큰을 찾지 못했습니다")
    token = m.group(1)
    csrf_header = "X-CSRF-TOKEN"
    mh = re.search(r'name="_csrf_header"\s+content="([^"]+)"', html)
    if mh:
        csrf_header = mh.group(1)

    plans = []
    page = 1
    seen = set()
    while True:
        body = json.dumps({
            "keyword": "", "searchSaleSp": "SALE", "searchOrderType": "RE",
            "page": page, "recordSize": 500, "searchSection": "mvno",
            "searchMno": "", "searchNetrok": "", "searchCombination": "",
            "searchCompanyList": "", "searchSalePriceTermFrom": 0,
            "searchSalePriceTermTo": 200000, "searchPlanTag": "",
        }).encode("utf-8")
        raw = http_request(
            list_url.replace("planList/mvno", "getPlanlist"), data=body, opener=opener,
            headers={"Content-Type": "application/json; charset=utf-8",
                     "Accept": "application/json", csrf_header: token,
                     "Origin": "https://www.smtong.co.kr", "Referer": list_url})
        d = json.loads(raw.decode("utf-8"))
        if d.get("code") != 200:
            raise RuntimeError("세모통 목록 응답 오류: code=%s message=%s" % (d.get("code"), d.get("message")))
        items = d.get("data") or []
        total = to_int(d.get("totalCnt")) or 0
        for it in items:
            pid = it.get("id")
            if pid in seen:
                continue
            seen.add(pid)
            p = map_smtong(it)
            if p:
                plans.append(p)
        if not items or page * 500 >= total or page > 30:
            break
        page += 1
        time.sleep(DELAY)
    return plans, "공개 요금제 목록 AJAX(비로그인) %d페이지 전체 수집" % page


def map_smtong(x):
    if x.get("id") is None:
        return None
    sd = to_int(x.get("supDataVal"))
    stot = to_int(x.get("supDataTotal"))
    dd = to_int(x.get("dailyData"))
    unlimited = sd is not None and sd >= 10238976
    ql = "" if unlimited else qos_label(x.get("supQos"), base=1024.0)
    if unlimited:
        data_text = "데이터 무제한"
        total_gb = None
        data_unlim = "무제한"
    else:
        gb = (sd or 0) / 1024.0
        dgb = (dd or 0) / 1024.0
        parts = []
        if gb > 0:
            parts.append("월 %sGB" % fmt_num(gb))
        if dgb > 0:
            parts.append("매일 %sGB" % fmt_num(dgb))
        if not parts:
            parts.append("데이터 없음")
        data_text = " + ".join(parts)
        if ql:
            data_text += " + " + ql
        total_gb = (stot / 1024.0) if stot else (gb + dgb * 30)
        data_unlim = ql if ql else "정량만"

    v = to_int(x.get("supCallVal"))
    vu = v is not None and v >= 9999
    if vu:
        voice = "무제한"
    elif v is None:
        voice = ""
    elif v <= 0:
        voice = "통화 없음"
    else:
        voice = "%d분" % v
    bu = (x.get("supCallBugaVal") or "").strip()
    if bu and bu not in ("0분", "-") and not vu:
        voice += " (부가 %s)" % bu
    s = to_int(x.get("supSmsVal"))
    if s is not None and s >= 9999:
        sms = "무제한"
    elif s is None:
        sms = ""
    elif s <= 0:
        sms = "문자 없음"
    else:
        sms = "%d건" % s

    promo = to_int(x.get("salePrice"))
    after = to_int(x.get("afterPrice"))
    pv = to_int(x.get("promotionPeriodVal")) or 0
    if pv >= 9999:
        is_lifetime = True
        promo_months = 0
    elif pv == 0:
        if promo is not None and after is not None and promo == after:
            is_lifetime = True
        else:
            is_lifetime = False
        promo_months = 0
    else:
        is_lifetime = False
        promo_months = pv
        if after is not None and promo is not None and after < promo:
            after = promo
    if is_lifetime and promo is not None:
        after = promo
    total_12m, total_24m = calc_totals(promo, promo_months, after, is_lifetime)

    second = (x.get("secondPrice") or "").strip()
    is_payback = bool(second)
    benefit_price = None
    if is_payback:
        mm = re.fullmatch(r"(?:월\s*)?([\d,]+)\s*원", second)
        if mm:
            benefit_price = to_int(mm.group(1).replace(",", ""))

    benefit_lines = [t.strip() for t in (x.get("benefit") or "").split("|") if t.strip()]
    seen = []
    for t in benefit_lines:
        if t not in seen:
            seen.append(t)
    if is_payback:
        seen.insert(0, "실제 체감가: %s" % second)
    benefit_text = trim_text(" · ".join(seen[:9]))

    # ---- 데이터 쉐어링/테더링: 세모통 목록 API·상세 페이지에 해당 항목이 없어 문구에서만 추출
    plan_label = (x.get("planNameSmt") or x.get("planName") or "").strip()
    ext = extract_sharing_text(plan_label, benefit_text)
    if ext:
        data_sharing, sharing_status = ext
        tethering_info = "요금제 문구에서 추출: " + ext[0]
    else:
        data_sharing, sharing_status, tethering_info = "미표기", "미표기", ""

    return make_plan(
        id="smtong-%s" % x.get("id"), source="smtong", source_name="세모통",
        carrier=(x.get("hostNm") or "").strip(), network=norm_network(x.get("mno")),
        gen=norm_gen(x.get("planType")),
        plan_name=(x.get("planNameSmt") or x.get("planName") or "").strip(),
        data_text=data_text, data_bucket=data_bucket_from_gb(total_gb, unlimited, promo),
        data_unlimited=data_unlim, voice=voice, voice_unlimited=vu, sms=sms,
        promo_price=promo, promo_months=promo_months, is_lifetime=is_lifetime, after_price=after,
        total_12m=total_12m, total_24m=total_24m, is_payback_price=is_payback,
        benefit_price=benefit_price, benefit_text=benefit_text, usim_info="", esim_info="",
        data_sharing=data_sharing, sharing_status=sharing_status, tethering_info=tethering_info,
        detail_url="https://www.smtong.co.kr/pbm/plan/planDetail/mvno?planid=%s" % x.get("id"),
    )


# ----------------------------------------------------------------------------- 아정당
def collect_ajd():
    data = None
    note_src = ""
    errors = []
    for url in ("https://mvno.rejoice.kr/data.json", "https://rejoice.kr/mvno/data.json"):
        try:
            raw = http_request(url)
            data = json.loads(raw.decode("utf-8"))
            note_src = url
            break
        except Exception as e:  # noqa: BLE001
            errors.append("%s: %s" % (url, e))
    if data is None:
        local = HERE.parent / "mvno" / "data.json"
        if local.exists():
            data = json.loads(local.read_text(encoding="utf-8"))
            note_src = "로컬 ../mvno/data.json (온라인 조회 실패: %s)" % "; ".join(errors)
    if data is None:
        raise RuntimeError("아정당 data.json을 불러오지 못했습니다: " + "; ".join(errors))
    plans = []
    for p in (data.get("plans") or []):
        mapped = map_ajd(p, data)
        if mapped:
            plans.append(mapped)
    note = "기존 아정당 월별 대시보드 data.json 참조 (%s · %s 기준)" % (
        data.get("updated_label") or data.get("month") or "", note_src)
    return plans, note


def parse_ajd_data(text):
    """'월 11GB +일 2GB +3Mbps' 같은 문자열에서 월/일 데이터와 QoS를 뽑는다."""
    s = text or ""
    monthly = 0.0
    daily = 0.0
    mm = re.search(r"월\s*([\d.]+)\s*(GB|MB)", s)
    if mm:
        v = float(mm.group(1))
        monthly = v if mm.group(2) == "GB" else v / 1024.0
    dm = re.search(r"(?:매일|일)\s*([\d.]+)\s*(GB|MB)", s)
    if dm:
        v = float(dm.group(1))
        daily = v if dm.group(2) == "GB" else v / 1024.0
    qm = re.search(r"(\d+(?:\.\d+)?)\s*Mbps", s)
    ql = ""
    if qm:
        ql = "%gMbps" % float(qm.group(1))
    return monthly, daily, ql


def parse_ajd_usim(text):
    usim_parts = []
    esim = ""
    for line in (text or "").split("\n"):
        if ":" not in line:
            continue
        k, v = [t.strip() for t in line.split(":", 1)]
        if v == "-" or not v:
            continue
        if k == "일반유심":
            usim_parts.append("일반유심 " + v)
        elif k.startswith("NFC"):
            usim_parts.append("NFC " + v)
        elif k.lower() == "esim":
            esim = "eSIM " + v
    return " · ".join(usim_parts), esim


def map_ajd(p, data):
    if not p.get("id"):
        return None
    data_text = (p.get("data") or "").strip()
    monthly, daily, ql = parse_ajd_data(data_text)
    total_gb = monthly + daily * 30 if daily > 0 else monthly
    data_unlim = ql if ql else "정량만"

    vs = (p.get("voice_sms") or "").strip()
    if "/" in vs:
        voice, sms = [t.strip() for t in vs.split("/", 1)]
    else:
        voice, sms = vs, ""
    vu = "무제한" in voice

    promo = to_int(p.get("price_num"))
    after = to_int(p.get("after_price_num"))
    dur = (p.get("duration") or "").strip()
    if dur == "평생" or after is None:
        is_lifetime = True
        promo_months = 0
        after = promo
    else:
        is_lifetime = False
        m = re.match(r"(\d+)", dur)
        promo_months = int(m.group(1)) if m else 0
    total_12m, total_24m = calc_totals(promo, promo_months, after, is_lifetime)

    cat = (p.get("category") or "").strip()
    bucket = cat if cat in BUCKETS else data_bucket_from_gb(total_gb, False, promo)
    usim_info, esim_info = parse_ajd_usim(p.get("usim"))
    benefit_text = trim_text(p.get("notes") or "", limit=500)

    # ---- 데이터 쉐어링/테더링: 아정당 엑셀에는 전용 컬럼이 없고 '특이사항' 문구에서만 추출
    ext = extract_sharing_text(p.get("name"), p.get("notes"))
    if ext:
        data_sharing, sharing_status = ext
        tethering_info = "특이사항 문구에서 추출: " + ext[0]
    else:
        data_sharing, sharing_status, tethering_info = "미표기", "미표기", ""

    return make_plan(
        id="ajd-%s" % p.get("id"), source="ajd", source_name="아정당",
        carrier=(p.get("carrier") or "").strip(), network=norm_network(p.get("network")),
        gen=norm_gen(p.get("speed")), plan_name=(p.get("name") or "").strip(),
        data_text=data_text, data_bucket=bucket, data_unlimited=data_unlim,
        voice=voice, voice_unlimited=vu, sms=sms,
        promo_price=promo, promo_months=promo_months, is_lifetime=is_lifetime, after_price=after,
        total_12m=total_12m, total_24m=total_24m, is_payback_price=False,
        benefit_price=None, benefit_text=benefit_text, usim_info=usim_info, esim_info=esim_info,
        data_sharing=data_sharing, sharing_status=sharing_status, tethering_info=tethering_info,
        detail_url=(data.get("source_url") or "https://mvno.rejoice.kr/"),
    )


# ----------------------------------------------------------------------------- 알뜰폰허브
def probe_mvnohub():
    """KAIT 알뜰폰허브: 해외 IP 차단 여부만 확인한다(우회하지 않음)."""
    url = "https://www.mvnohub.kr/rest/product/search?page=0&size=1&sortBy=order&sortDirection=DESC"
    try:
        raw = http_request(url, headers={"Accept": "application/json",
                                         "Referer": "https://www.mvnohub.kr/product/products.do"},
                           timeout=20)
        text = raw.decode("utf-8", "replace")
        if "Web Page Blocked" in text or "해외에서의 접속을 차단" in text:
            return "blocked", "해외 IP 접속 차단(Web Page Blocked) — 국내 회선에서만 열려 해외 서버의 자동 스크립트로는 수집 불가"
        try:
            d = json.loads(text)
            pr = d.get("pageResult") or {}
            if pr.get("totalElements"):
                return "reachable", "REST 응답은 열리지만 이 스크립트에는 파서가 없어 집계에서 제외 (totalElements=%s)" % pr.get("totalElements")
        except ValueError:
            pass
        return "blocked", "응답이 요금제 JSON이 아님 — 자동 수집 불가"
    except Exception as e:  # noqa: BLE001
        return "error", "조회 실패: %s" % e


# ----------------------------------------------------------------------------- main
def main():
    started = datetime.now(KST)
    sources = []
    all_plans = []

    collectors = [
        ("moyo", collect_moyo),
        ("phoneb", collect_phoneb),
        ("smtong", collect_smtong),
        ("ajd", collect_ajd),
    ]

    for sid, fn in collectors:
        meta = SOURCE_META[sid]
        t0 = time.time()
        try:
            plans, note = fn()
            status = "ok"
        except Exception as e:  # noqa: BLE001
            plans, note, status = [], "수집 오류: %s" % e, "error"
        sources.append({
            "id": sid, "name": meta["name"], "url": meta["url"], "count": len(plans),
            "status": status, "note": note, "fetched_at": now_iso(),
        })
        print("[%s] %s %d건 (%.1fs) — %s" % (sid, status, len(plans), time.time() - t0, note))
        all_plans.extend(plans)
        time.sleep(DELAY)

    # 알뜰폰허브 상태 확인(수집 시도가 아니라 차단 여부 기록)
    t0 = time.time()
    hb_status, hb_note = probe_mvnohub()
    print("[mvnohub] %s (%.1fs) — %s" % (hb_status, time.time() - t0, hb_note))
    meta = SOURCE_META["mvnohub"]
    src_hb = {"id": "mvnohub", "name": meta["name"], "url": meta["url"], "count": 0,
              "status": hb_status, "note": hb_note, "fetched_at": now_iso()}

    # 출처 순서 정리
    by_id = {s["id"]: s for s in sources}
    by_id["mvnohub"] = src_hb
    ordered = [by_id[sid] for sid in SOURCE_ORDER if sid in by_id]

    # 중복 id 점검(같은 출처 안에서만 유일하면 됨)
    ids = [p["id"] for p in all_plans]
    dup = len(ids) - len(set(ids))
    if dup:
        print("경고: 중복 id %d건 제거" % dup, file=sys.stderr)
        seen = set()
        uniq = []
        for p in all_plans:
            if p["id"] in seen:
                continue
            seen.add(p["id"])
            uniq.append(p)
        all_plans = uniq

    now = datetime.now(KST)
    out = {
        "updated_at": now.replace(microsecond=0).isoformat(),
        "updated_label": now.strftime("%Y-%m-%d %H:%M") + " 기준",
        "date": now.strftime("%Y-%m-%d"),
        "total_plans": len(all_plans),
        "sources": ordered,
        "buckets": BUCKETS,
        "durations": DURATIONS,
        "networks": NETWORKS,
        "speeds": SPEEDS,
        "plans": all_plans,
    }
    tmp = OUT_PATH.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    os.replace(tmp, OUT_PATH)

    ok_sources = [s for s in ordered if s["status"] == "ok"]
    print("완료: %d건 / %d곳 수집 (%s) · %.1f초 · %s" % (
        len(all_plans), len(ok_sources), ", ".join("%s %d" % (s["name"], s["count"]) for s in ok_sources),
        (datetime.now(KST) - started).total_seconds(), OUT_PATH))


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # noqa: BLE001
        print("수집 실패: %s" % exc, file=sys.stderr)
        sys.exit(1)
