#!/usr/bin/env python3
"""
University of Mannheim Exchange Course Catalog Scraper & Excel/JSON Exporter.

Fetches English-taught exchange courses directly from uni-mannheim.de, parses
weekly/fortnightly/single-date/block schedules into exact ISO date sessions,
and writes both:
  1. docs/data/courses.json  (consumed dynamically by the interactive web planner)
  2. outputs/mannheim_english_courses.xlsx (formatted multi-sheet Excel catalog)
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import json
import re
import time
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import requests

BASE_URL = (
    "https://www.uni-mannheim.de/en/academics/coming-to-mannheim/"
    "exchange-students/courses/course-catalog/"
)

CATALOG_PAGES = [
    ("Business Administration", "business-school-bachelors-level-all/", "Bachelor"),
    ("Business Administration", "business-school-masters-level-all/", "Master"),
    ("Social Sciences", "social-sciences-bachelors-level-all/", "Bachelor"),
    ("Social Sciences", "social-sciences-masters-level-all/", "Master"),
    ("School of Humanities", "humanities-all/", "All"),
    ("Economics", "economics-all/", "All"),
    ("Law", "law-all/", "All"),
    (
        "Business Informatics & Math",
        "business-informatics-and-mathematics-in-business-and-economics-all/",
        "All",
    ),
    ("University-wide Electives", "university-wide-electives/", "All"),
    ("German Language & Culture", "courses-on-german-language-and-culture/", "All"),
]

WEEKDAY_MAP = {
    "monday": 0,
    "tuesday": 1,
    "wednesday": 2,
    "thursday": 3,
    "friday": 4,
    "saturday": 5,
    "sunday": 6,
}

VOID_TAGS = {
    "area", "base", "br", "col", "embed", "hr", "img",
    "input", "link", "meta", "param", "source", "track", "wbr",
}


class CardExtractor(HTMLParser):
    """Extracts top-level .tx-uma-portal-event course card HTML blocks."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.cards: list[str] = []
        self._buf: list[str] | None = None
        self._depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        raw = self.get_starttag_text() or ""
        attr = dict(attrs)
        classes = (attr.get("class") or "").split()
        if (
            self._buf is None
            and tag == "div"
            and "tx-uma-portal-event" in classes
            and attr.get("data-event-id")
        ):
            self._buf = [raw]
            self._depth = 1
            return
        if self._buf is not None:
            self._buf.append(raw)
            if tag not in VOID_TAGS:
                self._depth += 1

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if self._buf is not None:
            self._buf.append(self.get_starttag_text() or "")

    def handle_endtag(self, tag: str) -> None:
        if self._buf is None:
            return
        self._buf.append(f"</{tag}>")
        if tag not in VOID_TAGS:
            self._depth -= 1
        if self._depth == 0:
            self.cards.append("".join(self._buf))
            self._buf = None

    def handle_data(self, data: str) -> None:
        if self._buf is not None:
            self._buf.append(data)

    def handle_entityref(self, name: str) -> None:
        if self._buf is not None:
            self._buf.append(f"&{name};")

    def handle_charref(self, name: str) -> None:
        if self._buf is not None:
            self._buf.append(f"&#{name};")


class DOMNode:
    def __init__(self, tag: str, attrs: list[tuple[str, str | None]] | None = None) -> None:
        self.tag = tag
        self.attrs = dict(attrs or [])
        self.children: list[DOMNode | str] = []

    def classes(self) -> list[str]:
        return (self.attrs.get("class") or "").split()

    def text(self, omit_class: str | None = None) -> str:
        parts: list[str] = []
        for child in self.children:
            if isinstance(child, str):
                parts.append(child)
            elif omit_class and omit_class in child.classes():
                continue
            else:
                parts.append(child.text(omit_class))
        return clean_ws(" ".join(parts))

    def walk(self):
        yield self
        for child in self.children:
            if isinstance(child, DOMNode):
                yield from child.walk()


class TreeBuilder(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = DOMNode("root")
        self._stack = [self.root]

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        node = DOMNode(tag, attrs)
        self._stack[-1].children.append(node)
        if tag not in VOID_TAGS:
            self._stack.append(node)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        self._stack[-1].children.append(DOMNode(tag, attrs))

    def handle_endtag(self, tag: str) -> None:
        for i in range(len(self._stack) - 1, 0, -1):
            if self._stack[i].tag == tag:
                self._stack = self._stack[:i]
                break

    def handle_data(self, data: str) -> None:
        self._stack[-1].children.append(data)


def clean_ws(text: str | None) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def parse_ects(raw: str) -> float:
    m = re.search(r"(\d+(?:[.,]\d+)?)", raw or "")
    return float(m.group(1).replace(",", ".")) if m else 0.0


def infer_level(catalog_level: str, suitable_for: str) -> str:
    if catalog_level in ("Bachelor", "Master"):
        return catalog_level
    low = (suitable_for or "").lower()
    has_b = "bachelor" in low
    has_m = "master" in low
    if has_b and not has_m:
        return "Bachelor"
    if has_m and not has_b:
        return "Master"
    if has_b and has_m:
        return "Bachelor / Master"
    return "All"


def parse_german_date(s: str) -> dt.date | None:
    m = re.match(r"^(\d{2})\.(\d{2})\.(\d{4})$", clean_ws(s))
    if not m:
        return None
    return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))


def parse_schedule_slot(raw_sched: dict[str, str]) -> dict[str, Any] | None:
    """Convert a Mannheim catalog schedule row into normalized slot metadata + ISO dates."""
    pattern_raw = clean_ws(raw_sched.get("day_pattern", ""))
    dates_raw = clean_ws(raw_sched.get("dates", ""))
    time_raw = clean_ws(raw_sched.get("time", ""))
    room = clean_ws(raw_sched.get("room", ""))

    has_warning = "⚠" in pattern_raw
    pattern_clean = re.sub(r"^[^\w]+", "", pattern_raw).strip()

    tm = re.match(r"^(\d{2}:\d{2})\s*[–-]\s*(\d{2}:\d{2})$", time_raw)
    if not tm or not dates_raw:
        return None
    start_time, end_time = tm.group(1), tm.group(2)

    parts = [p.strip() for p in re.split(r"\s*[–-]\s*", dates_raw) if p.strip()]
    d_start = parse_german_date(parts[0]) if parts else None
    d_end = parse_german_date(parts[1]) if len(parts) > 1 else d_start
    if not d_start or not d_end or d_end < d_start:
        return None

    low = pattern_clean.lower()
    weekday = d_start.weekday()
    for name, idx in WEEKDAY_MAP.items():
        if name in low:
            weekday = idx
            break

    sessions: list[str] = []
    if "fortnightly" in low or "biweekly" in low:
        recurrence = "fortnightly"
        cur = d_start
        while cur <= d_end:
            sessions.append(cur.isoformat())
            cur += dt.timedelta(days=14)
    elif "block date + sat" in low:
        recurrence = "block+sat"
        cur = d_start
        while cur <= d_end:
            if cur.weekday() <= 5:  # Mon-Sat
                sessions.append(cur.isoformat())
            cur += dt.timedelta(days=1)
    elif "block date" in low:
        recurrence = "block"
        cur = d_start
        while cur <= d_end:
            if cur.weekday() <= 4:  # Mon-Fri
                sessions.append(cur.isoformat())
            cur += dt.timedelta(days=1)
    elif "single date" in low or d_start == d_end:
        recurrence = "single"
        sessions.append(d_start.isoformat())
    else:
        recurrence = "weekly"
        cur = d_start
        while cur <= d_end:
            sessions.append(cur.isoformat())
            cur += dt.timedelta(days=7)

    return {
        "weekday": weekday,
        "day_pattern": pattern_clean,
        "recurrence": recurrence,
        "start_time": start_time,
        "end_time": end_time,
        "first_date": d_start.isoformat(),
        "last_date": d_end.isoformat(),
        "room": room,
        "warning": has_warning,
        "dates": sessions,
    }


def parse_card(raw_html: str, school: str, catalog_level: str, source_url: str) -> dict[str, Any]:
    tb = TreeBuilder()
    tb.feed(raw_html)
    root = tb.root
    card = next(
        (
            n
            for n in root.walk()
            if n.tag == "div"
            and "tx-uma-portal-event" in n.classes()
            and n.attrs.get("data-event-id")
        ),
        root,
    )
    nodes = list(card.walk())
    title_node = next(
        (n for n in nodes if n.tag == "div" and "tx-uma-portal-event-title" in n.classes()),
        None,
    )
    title = title_node.text("tx-uma-portal-event-title-info") if title_node else ""

    row_fields: dict[str, str] = {}
    for row in (n for n in nodes if n.tag == "div" and "row" in n.classes()):
        cols = [
            c
            for c in row.children
            if isinstance(c, DOMNode)
            and c.tag == "div"
            and any(cls.startswith("column") for cls in c.classes())
        ]
        i = 0
        while i < len(cols):
            strong = next((x for x in cols[i].walk() if x.tag == "strong"), None)
            if strong:
                label = clean_ws(strong.text()).rstrip(":")
                if label.startswith("Credit hours"):
                    label = "Credit hours"
                value = cols[i + 1].text() if i + 1 < len(cols) else ""
                value = re.sub(r"^" + re.escape(clean_ws(strong.text())) + r"\s*", "", value)
                if label and value:
                    row_fields[label] = value
                    i += 2
                    continue
            i += 1

    raw_schedules: list[dict[str, str]] = []
    for table in (n for n in nodes if n.tag == "table" and "tx-uma-portal-series" in n.classes()):
        for tr in (n for n in table.walk() if n.tag == "tr"):
            cells = [
                clean_ws(c.text())
                for c in tr.children
                if isinstance(c, DOMNode) and c.tag in ("td", "th")
            ]
            if cells:
                raw_schedules.append(
                    {
                        "day_pattern": cells[0] if len(cells) > 0 else "",
                        "dates": cells[1] if len(cells) > 1 else "",
                        "time": cells[2] if len(cells) > 2 else "",
                        "room": cells[3] if len(cells) > 3 else "",
                    }
                )

    parsed_slots = [s for rs in raw_schedules if (s := parse_schedule_slot(rs)) is not None]
    portal_url = ""
    for a in (n for n in nodes if n.tag == "a" and n.attrs.get("href")):
        href = a.attrs["href"] or ""
        if "portal2.uni-mannheim.de" in href:
            portal_url = href
            break

    ects_raw = row_fields.get("ECTS", "")
    suitable_for = row_fields.get("Course suitable for", "")
    level = infer_level(catalog_level, suitable_for)

    return {
        "id": card.attrs.get("data-event-id", ""),
        "title": title,
        "school": school,
        "schools": [school],
        "level": level,
        "course_type": row_fields.get("Course type", ""),
        "ects": parse_ects(ects_raw),
        "ects_raw": ects_raw,
        "language": row_fields.get("Language of instruction", ""),
        "suitable_for": suitable_for,
        "instructor": row_fields.get("Instructor(s)", ""),
        "attendance": row_fields.get("Attendance", ""),
        "portal_url": portal_url,
        "source_url": source_url,
        "slots": parsed_slots,
        "schedule_tba": len(parsed_slots) == 0,
        "schedule_warning": any(s["warning"] for s in parsed_slots),
    }


def fetch_all_courses(
    include_german: bool = False,
    delay_seconds: float = 0.35,
    timeout: int = 25,
) -> dict[str, Any]:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (compatible; MannheimCoursePlanner/1.0; "
                "+https://github.com/mannheim-course-planner)"
            )
        }
    )

    raw_rows: list[dict[str, Any]] = []
    page_stats: list[dict[str, Any]] = []
    errors: list[dict[str, str]] = []

    for idx, (school, slug, level) in enumerate(CATALOG_PAGES):
        url = BASE_URL + slug
        if idx > 0 and delay_seconds > 0:
            time.sleep(delay_seconds)
        try:
            resp = session.get(url, timeout=timeout)
            resp.raise_for_status()
            extractor = CardExtractor()
            extractor.feed(resp.text)
            kept = 0
            for raw_card in extractor.cards:
                if not include_german and 'data-lang="en"' not in raw_card:
                    continue
                course = parse_card(raw_card, school, level, url)
                if not include_german and course["language"].lower() != "english":
                    continue
                raw_rows.append(course)
                kept += 1
            page_stats.append(
                {
                    "school": school,
                    "level": level,
                    "url": url,
                    "total_cards": len(extractor.cards),
                    "kept_courses": kept,
                }
            )
            print(f"[OK] {school} ({level}): {kept} courses kept / {len(extractor.cards)} cards")
        except Exception as exc:
            errors.append({"url": url, "error": str(exc)})
            print(f"[ERR] {url}: {exc}")

    # Deduplicate cross-listed offerings while retaining all school memberships
    dedup: dict[tuple[Any, ...], dict[str, Any]] = {}
    for c in raw_rows:
        slot_sig = tuple(
            (s["day_pattern"], s["first_date"], s["last_date"], s["start_time"], s["end_time"])
            for s in c["slots"]
        )
        key = (c["id"], c["title"], slot_sig, c["instructor"], c["ects_raw"])
        if key not in dedup:
            dedup[key] = c
        else:
            existing = dedup[key]
            if c["school"] not in existing["schools"]:
                existing["schools"].append(c["school"])

    courses = sorted(dedup.values(), key=lambda x: (x["school"], x["level"], x["title"]))
    # Guarantee unique client-side keys if same event ID appears with distinct slot signatures
    seen_ids: dict[str, int] = collections.Counter()
    for c in courses:
        base_id = c["id"] or re.sub(r"[^a-z0-9]+", "-", c["title"].lower())[:24]
        seen_ids[base_id] += 1
        c["uid"] = base_id if seen_ids[base_id] == 1 else f"{base_id}-{seen_ids[base_id]}"

    all_dates = sorted({d for c in courses for s in c["slots"] for d in s["dates"]})
    semester_start = all_dates[0] if all_dates else "2027-02-15"
    semester_end = all_dates[-1] if all_dates else "2027-06-05"

    school_counts = dict(collections.Counter(s for c in courses for s in c["schools"]))
    return {
        "retrieved_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source_catalog_url": BASE_URL,
        "semester_bounds": {"first_session": semester_start, "last_session": semester_end},
        "total_raw_entries": len(raw_rows),
        "unique_courses": len(courses),
        "scheduled_courses": sum(not c["schedule_tba"] for c in courses),
        "tba_courses": sum(c["schedule_tba"] for c in courses),
        "school_counts": school_counts,
        "pages": page_stats,
        "errors": errors,
        "courses": courses,
    }


def export_excel(catalog: dict[str, Any], xlsx_path: Path) -> None:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    header_fill = PatternFill("solid", fgColor="142B48")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    ws = wb.active
    ws.title = "Courses"
    headers = [
        "Event ID", "Course Title", "School(s)", "Level", "Type",
        "ECTS", "Language", "Instructor", "Schedule Slots", "TBA?", "Portal URL",
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for c in catalog["courses"]:
        slot_txt = "; ".join(
            f"{s['day_pattern']} {s['start_time']}-{s['end_time']} ({s['first_date']}"
            + (f" to {s['last_date']}" if s["first_date"] != s["last_date"] else "")
            + ")"
            for s in c["slots"]
        )
        ws.append(
            [
                c["id"],
                c["title"],
                ", ".join(c["schools"]),
                c["level"],
                c["course_type"],
                c["ects"],
                c["language"],
                c["instructor"],
                slot_txt or "Not published",
                "Yes" if c["schedule_tba"] else "No",
                c["portal_url"],
            ]
        )

    widths = [14, 48, 28, 16, 18, 8, 12, 26, 48, 8, 36]
    for col_idx, width in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"

    # Sheet 2: Summary by School
    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    for cell in ws_sum[1]:
        cell.fill = header_fill
        cell.font = header_font
    ws_sum.append(["Retrieved (UTC)", catalog["retrieved_at"]])
    ws_sum.append(["Unique Courses", catalog["unique_courses"]])
    ws_sum.append(["Courses with Published Schedule", catalog["scheduled_courses"]])
    ws_sum.append(["Courses with TBA Schedule", catalog["tba_courses"]])
    ws_sum.append(["First Session Date", catalog["semester_bounds"]["first_session"]])
    ws_sum.append(["Last Session Date", catalog["semester_bounds"]["last_session"]])
    ws_sum.append([])
    ws_sum.append(["School", "Course Count"])
    for sc, cnt in sorted(catalog["school_counts"].items(), key=lambda kv: -kv[1]):
        ws_sum.append([sc, cnt])
    ws_sum.column_dimensions["A"].width = 36
    ws_sum.column_dimensions["B"].width = 28

    wb.save(xlsx_path)


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(
        description="Scrape live University of Mannheim exchange course catalog."
    )
    parser.add_argument(
        "--json-out",
        type=Path,
        default=root / "docs/data/courses.json",
        help="Output JSON path consumed by docs/index.html",
    )
    parser.add_argument(
        "--xlsx-out",
        type=Path,
        default=root / "outputs/mannheim_english_courses.xlsx",
        help="Output Excel workbook path",
    )
    parser.add_argument(
        "--include-german",
        action="store_true",
        help="Also include German-taught courses",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.35,
        help="Polite delay in seconds between catalog page requests",
    )
    args = parser.parse_args()

    catalog = fetch_all_courses(
        include_german=args.include_german,
        delay_seconds=args.delay,
    )
    args.json_out.parent.mkdir(parents=True, exist_ok=True)
    args.json_out.write_text(json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8")
    export_excel(catalog, args.xlsx_out)
    print(
        f"\nSaved {catalog['unique_courses']} unique courses "
        f"({catalog['scheduled_courses']} scheduled, {catalog['tba_courses']} TBA) "
        f"to {args.json_out} and {args.xlsx_out}"
    )


if __name__ == "__main__":
    main()
