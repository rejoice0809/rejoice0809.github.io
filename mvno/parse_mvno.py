#!/usr/bin/env python3
"""아정당 알뜰폰 요금제 엑셀(.xlsx) → rejoice.kr/mvno/data.json 파서.

매월 초 새 엑셀(예: downloads/ajd-mvno-2027-02.xlsx)을 받은 뒤
    python3 mvno/parse_mvno.py ../../downloads/ajd-mvno-2027-02.xlsx
처럼 실행하면 같은 스키마의 mvno/data.json을 덮어쓴다.

엑셀 형식: 시트 이름은 "분류(할인기간)" (예: "초특가(7개월)", "100GB이상(평생)"),
모든 시트의 1행 헤더는
  통신사, 통신망, 속도, 요금제, 데이터, 통화/문자, 월 요금, 할인 후 가격, 특이사항, 유심비
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("openpyxl이 필요합니다: pip install openpyxl")

KST = timezone(timedelta(hours=9))

CATEGORIES = ["초특가", "7~10GB", "15GB", "71GB", "100GB이상"]
DURATIONS = ["7개월", "12개월", "24개월", "평생"]
NETWORKS = ["SKT", "KT", "LG U+"]
HEADER = ["통신사", "통신망", "속도", "요금제", "데이터", "통화/문자", "월 요금", "할인 후 가격", "특이사항", "유심비"]

SHEET_RE = re.compile(r"^(?P<cat>.+)\((?P<dur>7개월|12개월|24개월|평생)\)$")
MONTH_RE = re.compile(r"(\d{4})-(\d{2})")

DEFAULT_SOURCE_TITLE = "2027년 1월 알뜰폰 요금제 추천! 확인하고 비교해보세요."
DEFAULT_SOURCE_URL = (
    "https://www.ajd.co.kr/contents/basic-tip/detail/"
    "2027%EB%85%84_1%EC%9B%94_%EC%95%8C%EB%9C%B0%ED%8F%B0_%EC%9A%94%EA%B8%88%EC%A0%9C_%EC%B6%94%EC%B2%9C!"
    "_%ED%99%95%EC%9D%B8%ED%95%98%EA%B3%A0_%EB%B9%84%EA%B5%90%ED%95%B4%EB%B3%B4%EC%84%B8%EC%9A%94.-73657"
)
DEFAULT_ATTACHMENT_URL = "https://attach.ajd.co.kr/TEMP/2027-01-01/01MB7YA0W9P1V7G3Y7HHBB0W00"


def clean_line(v) -> str:
    """셀 값을 한 줄 문자열로 정리(줄바꿈·연속 공백을 공백 하나로)."""
    if v is None:
        return ""
    s = str(v).replace("\r\n", "\n").replace("\r", "\n")
    parts = [p.strip() for p in s.split("\n")]
    s = " ".join(p for p in parts if p)
    return re.sub(r"[ \t]+", " ", s).strip()


def clean_block(v) -> str:
    """특이사항·유심비처럼 여러 줄을 유지할 값을 정리(줄마다 trim, 빈 줄 제거)."""
    if v is None:
        return ""
    s = str(v).replace("\r\n", "\n").replace("\r", "\n")
    lines = [p.strip() for p in s.split("\n")]
    return "\n".join(p for p in lines if p)


def parse_won(text: str):
    """'월 10원' → 10, '월 22,000원' → 22000. 숫자가 없으면 None."""
    if not text:
        return None
    m = re.search(r"([\d,]+)\s*원", text)
    if not m:
        return None
    try:
        return int(m.group(1).replace(",", ""))
    except ValueError:
        return None


def find_xlsx(explicit: str | None) -> str:
    if explicit:
        return explicit
    here = os.path.dirname(os.path.abspath(__file__))
    patterns = [
        os.path.join(os.getcwd(), "downloads", "ajd-mvno-*.xlsx"),
        os.path.join(here, "..", "..", "downloads", "ajd-mvno-*.xlsx"),
        os.path.join(here, "..", "ajd-mvno-*.xlsx"),
    ]
    cands = []
    for pat in patterns:
        cands.extend(glob.glob(os.path.normpath(pat)))
    if not cands:
        sys.exit("엑셀 파일을 찾지 못했습니다. 경로를 인자로 넘겨 주세요: python3 mvno/parse_mvno.py <xlsx>")
    return max(cands, key=os.path.getmtime)


def main() -> None:
    ap = argparse.ArgumentParser(description="아정당 알뜰폰 요금제 엑셀 → data.json")
    ap.add_argument("xlsx", nargs="?", help="엑셀 경로(생략 시 downloads/ajd-mvno-*.xlsx 최신)")
    ap.add_argument("--out", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "data.json"),
                    help="출력 data.json 경로")
    ap.add_argument("--month", help="기준 월(YYYY-MM). 생략 시 파일명에서 추출")
    ap.add_argument("--source-title", default=DEFAULT_SOURCE_TITLE)
    ap.add_argument("--source-url", default=DEFAULT_SOURCE_URL)
    ap.add_argument("--attachment-url", default=DEFAULT_ATTACHMENT_URL)
    ap.add_argument("--updated-label", help='예: "2027-01-01 기준". 생략 시 월초 날짜로 생성')
    args = ap.parse_args()

    path = find_xlsx(args.xlsx)
    m = MONTH_RE.search(os.path.basename(path))
    month = args.month or (f"{m.group(1)}-{m.group(2)}" if m else "")
    if not month:
        sys.exit("기준 월을 알 수 없습니다. --month YYYY-MM 으로 지정해 주세요.")

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)

    # 시트 순서를 분류·할인기간 기준으로 정렬
    sheet_rows = []
    for ws in wb.worksheets:
        mm = SHEET_RE.match(ws.title.strip())
        if not mm:
            continue
        cat, dur = mm.group("cat"), mm.group("dur")
        cat_idx = CATEGORIES.index(cat) if cat in CATEGORIES else len(CATEGORIES)
        dur_idx = DURATIONS.index(dur) if dur in DURATIONS else len(DURATIONS)
        sheet_rows.append((cat_idx, dur_idx, ws.title, cat, dur, ws))
    sheet_rows.sort(key=lambda t: (t[0], t[1]))

    plans = []
    carriers_seen = []
    for _, _, title, cat, dur, ws in sheet_rows:
        it = ws.iter_rows(values_only=True)
        try:
            header = [clean_line(c) for c in next(it)]
        except StopIteration:
            continue
        if header[: len(HEADER)] != HEADER:
            sys.exit(f"[{title}] 헤더가 예상과 다릅니다: {header}")
        for row in it:
            row = list(row) + [None] * (len(HEADER) - len(row))
            if all(v is None or str(v).strip() == "" for v in row[: len(HEADER)]):
                continue
            carrier = clean_line(row[0])
            network = clean_line(row[1])
            speed = clean_line(row[2])
            name = clean_line(row[3])
            data = clean_line(row[4])
            voice = clean_line(row[5])
            price_text = clean_line(row[6])
            after_text = clean_line(row[7])
            notes = clean_block(row[8])
            if notes == "-":
                notes = ""
            usim = clean_block(row[9])
            if carrier and carrier not in carriers_seen:
                carriers_seen.append(carrier)
            plans.append({
                "id": "",
                "category": cat,
                "duration": dur,
                "carrier": carrier,
                "network": network,
                "speed": speed,
                "name": name,
                "data": data,
                "voice_sms": voice,
                "price_text": price_text,
                "price_num": parse_won(price_text),
                "after_price_text": after_text,
                "after_price_num": None if after_text == "평생" else parse_won(after_text),
                "notes": notes,
                "usim": usim,
            })

    prefix = month.replace("-", "")
    for i, p in enumerate(plans, 1):
        p["id"] = f"{prefix}-{i:03d}"

    # 통신사는 요금제 수 많은 순, 같으면 이름순
    counts = {}
    for p in plans:
        counts[p["carrier"]] = counts.get(p["carrier"], 0) + 1
    carriers = sorted(carriers_seen, key=lambda c: (-counts.get(c, 0), c))

    # 분류·할인기간은 실제 등장한 것만(정해진 순서 유지)
    used_cats = [c for c in CATEGORIES if any(p["category"] == c for p in plans)]
    used_durs = [d for d in DURATIONS if any(p["duration"] == d for p in plans)]
    used_nets = [n for n in NETWORKS if any(p["network"] == n for p in plans)]

    now = datetime.now(KST)
    y, mo = month.split("-")
    updated_label = args.updated_label or f"{y}-{mo}-01 기준"
    source_updated = f"{y}.{mo}.01"

    data = {
        "updated_at": now.replace(microsecond=0).isoformat(),
        "updated_label": updated_label,
        "month": month,
        "source_updated": source_updated,
        "source_title": args.source_title,
        "source_url": args.source_url,
        "attachment_url": args.attachment_url,
        "total_plans": len(plans),
        "categories": used_cats,
        "durations": used_durs,
        "carriers": carriers,
        "networks": used_nets,
        "plans": plans,
    }

    out = args.out
    with open(out, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
        f.write("\n")

    print(f"{os.path.relpath(path)} → {os.path.relpath(out)}")
    print(f"기준 {month} · {len(plans)}개 요금제 · 분류 {len(used_cats)} · 할인기간 {len(used_durs)} · 통신사 {len(carriers)}")


if __name__ == "__main__":
    main()
