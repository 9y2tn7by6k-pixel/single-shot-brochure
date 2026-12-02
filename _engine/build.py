#!/usr/bin/env python3
"""Single Shot Construction – brochure builder.

Reads  brochure_data.xlsx  +  photos/
Writes _engine/_output/site/  (website, with PDFs in downloads/)

Usage (from the repository root):
    python _engine/build.py              # website + all PDFs
    python _engine/build.py --no-pdf     # website only (fast preview)
    python _engine/build.py --archive    # also save a dated copy of the workbook + PDFs in archive/
"""
from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import os
import re
import shutil
import sys
from pathlib import Path

from jinja2 import Environment, FileSystemLoader, select_autoescape
from markupsafe import Markup
from openpyxl import load_workbook
from PIL import Image, ImageOps

ENGINE = Path(__file__).resolve().parent
ROOT = ENGINE.parent
DATA = ROOT / "brochure_data.xlsx"
IMAGES = ROOT / "photos"
ARCHIVE = ROOT / "archive"
TEMPLATES = ENGINE / "templates"
ASSETS = ENGINE / "assets"
OUTPUT = ENGINE / "_output"
DIST = OUTPUT / "site"      # what gets published
BUILD = OUTPUT / "work"     # intermediate files + report (not published)

try:  # iPhone HEIC photos
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

WARNINGS: list[str] = []


def warn(msg: str) -> None:
    if msg in WARNINGS:
        return
    WARNINGS.append(msg)
    print("WARNING:", msg)


# ---------------------------------------------------------------------------
# Workbook reading
# ---------------------------------------------------------------------------

def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%Y")
    return str(v).strip() if not isinstance(v, (int, float)) else v


def yes(v) -> bool:
    return str(v).strip().lower() in ("yes", "y", "true", "1", "x")


def to_num(v, default=9999):
    try:
        return float(str(v).replace(",", "").replace("$", ""))
    except (TypeError, ValueError):
        return default


def read_kv(wb, name) -> dict:
    if name not in wb.sheetnames:
        warn(f"Tab '{name}' missing from workbook")
        return {}
    out = {}
    for row in wb[name].iter_rows(min_row=2, values_only=True):
        if row and row[0] and not str(row[0]).startswith("—"):
            out[str(row[0]).strip()] = clean(row[1] if len(row) > 1 else "")
    return out


def read_table(wb, name, optional=False) -> list[dict]:
    if name not in wb.sheetnames:
        if not optional:
            warn(f"Tab '{name}' missing from workbook")
        return []
    ws = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h).strip() if h else "" for h in rows[0]]
    out = []
    for r in rows[1:]:
        if not r or all(v in (None, "") for v in r):
            continue
        out.append({h: clean(v) for h, v in zip(headers, r) if h})
    return out


def shown(rows, key="Show"):
    """Rows with Show = Yes (or no Show column), sorted by Sort."""
    rows = [r for r in rows if key not in r or yes(r.get(key))]
    return sorted(rows, key=lambda r: to_num(r.get("Sort")))


def split_list(v, seps=r"[\n;]") -> list[str]:
    return [s.strip(" •-\t") for s in re.split(seps, str(v or "")) if s.strip(" •-\t")]


def split_csv(v) -> list[str]:
    return [s.strip() for s in str(v or "").split(",") if s.strip()]


def money(v) -> str:
    n = to_num(v, None)
    if n is None or n == 0:
        return ""
    if n >= 1_000_000:
        return f"${n / 1_000_000:.1f}M".replace(".0M", "M")
    if n >= 1_000:
        return f"${n / 1_000:.0f}K"
    return f"${n:,.0f}"


def slug(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", str(s).lower()).strip("-") or "x"


# ---------------------------------------------------------------------------
# Images
# ---------------------------------------------------------------------------

class ImageStore:
    SIZES = {"full": 2000, "card": 900, "thumb": 480}

    def __init__(self):
        self.index = {}
        self.stems = {}
        ok = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".svg", ".gif", ".tif", ".tiff"}
        if IMAGES.exists():
            for p in sorted(IMAGES.rglob("*")):
                if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in ok:
                    self.index[p.name.lower()] = p
                    self.stems.setdefault(p.stem.lower().strip(), p)
        self.used = set()
        self.out = DIST / "img"
        self.out.mkdir(parents=True, exist_ok=True)
        self.cache = {}

    def find(self, stem: str):
        """Filename (any extension) for a stem like 'P001-hero', or ''."""
        p = self.stems.get(str(stem).lower().strip())
        if p:
            self.used.add(p.name.lower())
        return p.name if p else ""

    def get(self, name: str, size: str = "card", label: str = "", where: str = "") -> dict:
        """Return {'src': relative url, 'placeholder': bool, 'name': filename}."""
        name = str(name or "").strip()
        key = (name.lower(), size)
        if key in self.cache:
            return self.cache[key]
        src = self.index.get(name.lower()) if name else None
        if name and not src:
            warn(f"Image not found: '{name}' ({where}). Put it in the /images folder or fix the filename.")
        if not src:
            res = {"src": self.placeholder(name or label or "photo"), "placeholder": True, "name": name}
            self.cache[key] = res
            return res
        if src.suffix.lower() == ".svg":
            dest = self.out / src.name
            shutil.copy2(src, dest)
            res = {"src": f"img/{src.name}", "placeholder": False, "name": name}
        else:
            w = self.SIZES[size]
            dest = self.out / f"{slug(src.stem)}-{w}.jpg"
            if src.suffix.lower() in (".png", ".gif"):
                dest = dest.with_suffix(".png")
            if not dest.exists() or dest.stat().st_mtime < src.stat().st_mtime:
                im = ImageOps.exif_transpose(Image.open(src))
                if im.width > w:
                    im = im.resize((w, round(im.height * w / im.width)), Image.LANCZOS)
                if dest.suffix == ".jpg":
                    im.convert("RGB").save(dest, "JPEG", quality=82, optimize=True, progressive=True)
                else:
                    im.save(dest, "PNG", optimize=True)
            res = {"src": f"img/{dest.name}", "placeholder": False, "name": name}
        self.cache[key] = res
        return res

    def placeholder(self, label: str) -> str:
        fn = f"ph-{slug(label)}.svg"
        dest = self.out / fn
        if not dest.exists():
            text = html.escape(label if "." in label else f"{label}")
            lines = "".join(
                f'<path d="M-50 {y} C 300 {y - 60}, 700 {y + 70}, 1250 {y - 20}" stroke="#ffffff" stroke-opacity="0.06" fill="none" stroke-width="2"/>'
                for y in range(40, 800, 34)
            )
            dest.write_text(
                f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1200 800" preserveAspectRatio="xMidYMid slice">'
                f'<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#5b6770"/>'
                f'<stop offset="1" stop-color="#2b3640"/></linearGradient></defs>'
                f'<rect width="1200" height="800" fill="url(#g)"/>{lines}'
                f'<g fill="#ffffff" fill-opacity="0.5" font-family="Arial, sans-serif" text-anchor="end">'
                f'<text x="1160" y="730" font-size="22" letter-spacing="5">PHOTO PLACEHOLDER</text>'
                f'<text x="1160" y="766" font-size="26">{text}</text></g></svg>'
            )
        return f"img/{fn}"


# ---------------------------------------------------------------------------
# Icons (simple 24x24 line icons, stroke = currentColor)
# ---------------------------------------------------------------------------

ICONS = {
    "building": '<path d="M4 21V5l8-3 8 3v16M2 21h20M8 8h2M14 8h2M8 12h2M14 12h2M8 16h2M14 16h2"/>',
    "road": '<path d="M7 21L10 3M17 21L14 3M12 5v2M12 10v2M12 15v3"/>',
    "excavator": '<path d="M3 18h11v-4H5zM6 21a1.5 1.5 0 100-3M11 21a1.5 1.5 0 100-3M3 21h11M8 14v-3h4l2 3M14 11l4-6 3 3-2 4"/>',
    "water": '<path d="M12 3s6 7 6 11a6 6 0 01-12 0c0-4 6-11 6-11z"/>',
    "hardhat": '<path d="M3 17h18M5 17v-3a7 7 0 0114 0v3M10 7V5h4v2M3 17v2h18v-2"/>',
    "clipboard": '<path d="M9 4h6v3H9zM7 5H5v16h14V5h-2M8 12l2 2 5-5M8 17h8"/>',
    "hammer": '<path d="M14 6l4 4M3 21l9-9M12 12l3 3M13 5l3-3 6 6-3 3z"/>',
    "bridge": '<path d="M2 18h20M4 18v-4M20 18v-4M2 12c4 0 6-5 10-5s6 5 10 5M8 18v-6M16 18v-6M12 18V9"/>',
    "leaf": '<path d="M5 19C5 9 11 4 20 4c0 9-5 15-15 15zM5 19l8-8"/>',
    "shield": '<path d="M12 3l8 3v6c0 5-4 8-8 9-4-1-8-4-8-9V6z M9 12l2 2 4-4"/>',
    "star": '<path d="M12 3l2.8 5.8 6.2.9-4.5 4.4 1 6.2L12 17.4 6.5 20.3l1-6.2L3 9.7l6.2-.9z"/>',
    "map": '<path d="M12 21s-7-6-7-11a7 7 0 0114 0c0 5-7 11-7 11z M12 12a2 2 0 100-4 2 2 0 000 4z"/>',
}


def icon(name, cls="icon"):
    p = ICONS.get(str(name).strip().lower(), ICONS["star"])
    return Markup(f'<svg class="{cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{p}</svg>')


FONT_FILES = {
    "Anton": [("Anton.woff2", "400")],
    "Archivo Black": [("ArchivoBlack.woff2", "400")],
    "Montserrat": [("Montserrat.woff2", "100 900")],
    "Inter": [("Inter-Regular.woff2", "400"), ("Inter-Medium.woff2", "500"), ("Inter-SemiBold.woff2", "600"), ("Inter-Bold.woff2", "700")],
    "DM Sans": [("DMSans.woff2", "100 1000")],
    "Source Sans 3": [("SourceSans3.woff2", "200 900")],
}


def font_faces(families, prefix):
    css = []
    for fam in families:
        for fn, weight in FONT_FILES.get(fam, []):
            css.append(f"@font-face{{font-family:'{fam}';src:url('{prefix}fonts/{fn}') format('woff2');font-weight:{weight};font-display:swap}}")
    return Markup("\n".join(css))


# ---------------------------------------------------------------------------
# Model
# ---------------------------------------------------------------------------

def build_model(images: ImageStore) -> dict:
    if not DATA.exists():
        sys.exit(f"Missing {DATA}")
    wb = load_workbook(DATA, data_only=True)

    settings = read_kv(wb, "Profile")
    company = settings

    heading_font = settings.get("Heading Font") or "Anton"
    body_font = settings.get("Body Font") or "Inter"
    for f, label in ((heading_font, "Heading Font"), (body_font, "Body Font")):
        if f not in FONT_FILES:
            warn(f"{label} '{f}' not available – using default")
    heading_font = heading_font if heading_font in FONT_FILES else "Anton"
    body_font = body_font if body_font in FONT_FILES else "Inter"

    def color(key, default):
        v = str(settings.get(key) or default).strip()
        if not re.fullmatch(r"#?[0-9A-Fa-f]{6}", v):
            warn(f"Settings '{key}' = '{v}' is not a hex color like #1E2A33 – using default")
            v = default
        return v if v.startswith("#") else "#" + v

    theme = {
        "dark": color("Color – Dark", "#1E2A33"),
        "accent": color("Color – Accent", "#C8662B"),
        "secondary": color("Color – Secondary", "#4F6B5A"),
        "paper": color("Color – Paper", "#F4F1EA"),
        "heading_font": heading_font,
        "body_font": body_font,
    }

    lf, lfw = images.find("logo"), images.find("logo-white")
    logo = images.get(lf, "card") if lf else None
    logo_dark = images.get(lfw, "card") if lfw else None
    cover_name = images.find("cover")
    if not cover_name:
        warn("No cover photo yet – add photos/cover.jpg")
    cover = images.get(cover_name, "full", label="cover.jpg")

    highlights = read_table(wb, "Highlights")
    glance = [{"Value": h.get("Title"), "Label": h.get("Text"), "Sort": h.get("Sort")} for h in shown(highlights) if str(h.get("Type")).lower() == "stat"]
    diffs = [{"Title": h.get("Title"), "Description": h.get("Text"), "Sort": h.get("Sort")} for h in shown(highlights) if str(h.get("Type")).lower().startswith("diff")]
    services = shown(read_table(wb, "Services"))
    for s_ in services:
        s_["icon_svg"] = icon(s_.get("Icon"))

    creds, naics = [], []
    for c in read_table(wb, "Credentials"):
        if not yes(c.get("Show")) or str(c.get("Status", "")).strip().lower() not in ("", "active"):
            continue
        if str(c.get("Type", "")).strip().upper() == "NAICS":
            naics.append({"Code": c.get("Item"), "Title": c.get("Value"), "Primary": c.get("Primary NAICS")})
        elif str(c.get("Value", "")).strip():
            creds.append({"Field": c.get("Item"), "Value": c.get("Value")})
        else:
            warn(f"Credential '{c.get('Item')}' is set to show but has no Value – skipped")
    cred = {c["Field"]: c["Value"] for c in creds}
    naics.sort(key=lambda n: (not yes(n.get("Primary")), str(n.get("Code"))))

    projects = []
    seen_ids = set()
    for p in shown(read_table(wb, "Projects")):
        pid = str(p.get("ID") or "").strip() or f"P{len(projects) + 1:03d}"
        if pid in seen_ids:
            warn(f"Duplicate project ID {pid}")
        seen_ids.add(pid)
        where = f"Projects > {pid}"
        if not p.get("Project Name"):
            warn(f"Project {pid} has no name – skipped")
            continue
        g_names = [n for n in (images.find(f"{pid}-{i}") for i in range(1, 31)) if n]
        hero_name = images.find(f"{pid}-hero") or images.find(pid) or (g_names[0] if g_names else "") or images.find(f"{pid}-after")
        if not hero_name and yes(p.get("Featured")):
            warn(f"Featured project {pid} has no photo yet – add photos/{pid}-hero.jpg")
        hero = images.get(hero_name, "full", label=f"{pid}-hero.jpg")
        hero_card = images.get(hero_name, "card", label=f"{pid}-hero.jpg")
        gallery = [images.get(g, "card") for g in g_names if g != hero_name]
        bn, an = images.find(f"{pid}-before"), images.find(f"{pid}-after")
        before = images.get(bn, "full") if bn and an else None
        after = images.get(an, "full") if bn and an else None
        lat, lon = to_num(p.get("Latitude"), None), to_num(p.get("Longitude"), None)
        loc = ", ".join(x for x in [str(p.get("City", "")), str(p.get("State", ""))] if x)
        projects.append({
            "id": pid,
            "slug": slug(pid),
            "featured": yes(p.get("Featured")),
            "name": p.get("Project Name"),
            "client": p.get("Client / Owner", ""),
            "client_type": p.get("Client Type", ""),
            "sector": p.get("Sector", ""),
            "role": p.get("Role", ""),
            "performed_by": p.get("Performed By", ""),
            "prior_firm": "prior firm" in str(p.get("Role", "")).lower(),
            "location": loc,
            "lat": lat, "lon": lon,
            "year": str(p.get("Year Completed", "")),
            "value": money(p.get("Contract Value")),
            "size": p.get("Size / Quantity", ""),
            "delivery": p.get("Delivery Method", ""),
            "summary": p.get("Summary", ""),
            "scope": split_list(p.get("Scope")),
            "highlights": split_list(p.get("Highlights")),
            "hero": hero, "hero_card": hero_card,
            "gallery": gallery,
            "before": before, "after": after,
            "reference": {
                "name": p.get("Reference Name", ""),
                "title": p.get("Reference Title / Org", ""),
                "contact": p.get("Reference Phone / Email", ""),
            } if yes(p.get("Show Reference")) and p.get("Reference Name") else None,
            "tags": [t.lower() for t in split_csv(p.get("Tags"))],
        })

    team = shown(read_table(wb, "Team"))
    for t in team:
        hs = images.find(slug(re.sub(r"[\[\]]", "", str(t.get("Name", "")))))
        t["photo"] = images.get(hs, "card") if hs else None
        t["initials"] = "".join(w[0] for w in re.sub(r"[\[\]]", "", str(t.get("Name", ""))).split()[:2]).upper()
        t["creds"] = split_list(t.get("Credentials"))
    testimonials = shown(read_table(wb, "Testimonials", optional=True))
    clients = shown(read_table(wb, "Clients", optional=True))
    for c in clients:
        ln = images.find(slug(c.get("Name", "")))
        c["logo"] = images.get(ln, "thumb") if ln else None

    editions = []
    for e in read_table(wb, "Editions"):
        if not e.get("Key"):
            continue
        editions.append({
            "key": slug(e["Key"]),
            "build": yes(e.get("Build")),
            "title": e.get("Title") or "Capabilities & Project Portfolio",
            "subtitle": e.get("Subtitle", ""),
            "sections": [s.strip().lower() for s in split_csv(e.get("Sections"))] or ["cover", "intro", "capability", "services", "featured", "projectlist", "team", "back"],
            "tags": [t.lower() for t in split_csv(e.get("Project Tags"))],
            "max_featured": int(to_num(e.get("Max Featured"), 6)),
            "web": yes(e.get("Show on Website")),
            "label": e.get("Download Label") or e.get("Title"),
        })

    # Sample-content check
    sample_hits = 0
    for sheet in wb.worksheets:
        if sheet.title in ("Instructions", "Lists"):
            continue
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if any(isinstance(v, str) and "[SAMPLE" in v.upper() for v in row):
                sample_hits += 1
    draft = yes(settings.get("Draft Mode", "Yes"))
    if sample_hits and not draft:
        warn(f"{sample_hits} rows still contain [SAMPLE] text while Draft Mode = No")

    return {
        "settings": settings, "company": company, "theme": theme,
        "logo": logo, "logo_dark": logo_dark, "cover": cover,
        "glance": glance, "diffs": diffs, "services": services,
        "creds": creds, "cred": cred, "naics": naics,
        "projects": projects, "team": team, "testimonials": testimonials, "clients": clients,
        "editions": editions, "draft": draft,
        "year": dt.date.today().year,
        "built": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


# ---------------------------------------------------------------------------
# Print pagination
# ---------------------------------------------------------------------------

SECTION_TITLES = {
    "intro": "Who We Are", "capability": "Credentials", "services": "Capabilities",
    "featured": "Featured Projects", "projectlist": "Project Experience", "team": "Our Team",
    "testimonials": "What Clients Say", "back": "Contact",
}


def paginate(model, ed) -> list[dict]:
    projects = model["projects"]
    if ed["tags"]:
        projects = [p for p in projects if set(p["tags"]) & set(ed["tags"])]
    featured = [p for p in projects if p["featured"]][: ed["max_featured"]]
    pages = []
    for sec in ed["sections"]:
        if sec == "cover":
            pages.append({"type": "cover"})
        elif sec == "capstatement":
            pages.append({"type": "capstatement", "projects": (featured or projects)[: ed["max_featured"] or 3]})
        elif sec == "intro":
            pages.append({"type": "intro"})
        elif sec == "capability":
            pages.append({"type": "capability"})
        elif sec == "services":
            if model["services"]:
                pages.append({"type": "services"})
        elif sec == "featured":
            for i, p in enumerate(featured):
                pages.append({"type": "project", "project": p, "first": i == 0})
        elif sec == "projectlist":
            per = 15
            for i in range(0, len(projects), per):
                pages.append({"type": "projectlist", "rows": projects[i:i + per], "first": i == 0, "total": len(projects)})
        elif sec == "team":
            per = 4
            for i in range(0, len(model["team"]), per):
                pages.append({"type": "team", "members": model["team"][i:i + per], "first": i == 0})
        elif sec == "testimonials":
            if model["testimonials"]:
                pages.append({"type": "testimonials"})
        elif sec == "back":
            pages.append({"type": "back"})
        else:
            warn(f"Edition '{ed['key']}': unknown section '{sec}'")
    toc = []
    for n, pg in enumerate(pages, start=1):
        pg["num"] = n
        pg["anchor"] = f"page-{n}"
        title = SECTION_TITLES.get(pg["type"] if pg["type"] != "project" else "featured")
        if pg["type"] in ("intro", "capability", "services", "back", "testimonials") or pg.get("first"):
            toc.append({"title": title, "num": n, "anchor": pg["anchor"]})
    for pg in pages:
        pg["section"] = SECTION_TITLES.get("featured" if pg["type"] == "project" else pg["type"], "")
    return pages, toc


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def make_env():
    env = Environment(loader=FileSystemLoader(TEMPLATES), autoescape=select_autoescape(["html", "j2"]), trim_blocks=True, lstrip_blocks=True)
    env.globals["icon"] = icon
    env.filters["nl2br"] = lambda s: Markup("<br>".join(html.escape(str(s or "")).splitlines()))
    return env


def render_pdf(html_path: Path, pdf_path: Path) -> list[str]:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page()
        page.goto(html_path.resolve().as_uri(), wait_until="networkidle")
        page.evaluate("document.fonts.ready")
        overflow = page.evaluate("""() => {
            const out = [];
            document.querySelectorAll('[data-fit]').forEach(el => {
              if (el.scrollHeight > el.clientHeight + 2) out.push(el.getAttribute('data-fit'));
            });
            return out;
        }""")
        page.pdf(path=str(pdf_path), prefer_css_page_size=True, print_background=True)
        browser.close()
    return overflow


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--no-pdf", action="store_true", help="skip PDF generation")
    ap.add_argument("--archive", action="store_true", help="save dated copy of workbook + PDFs in archive/")
    ap.add_argument("--preview", action="store_true", help="copy PDFs + website into preview/ (local review, not published)")
    args = ap.parse_args()

    if DIST.exists():
        shutil.rmtree(DIST)
    DIST.mkdir(parents=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    (DIST / "downloads").mkdir()
    shutil.copytree(ASSETS, DIST / "assets")

    images = ImageStore()
    model = build_model(images)
    env = make_env()

    # ---- PDFs -----------------------------------------------------------
    downloads = []
    # print HTML lives in dist/ during the build so relative paths (img/, assets/) resolve; removed afterwards
    for ed in model["editions"]:
        if not ed["build"]:
            continue
        pages, toc = paginate(model, ed)
        out_html = DIST / f"_print-{ed['key']}.html"
        out_html.write_text(env.get_template("print.html.j2").render(m=model, ed=ed, pages=pages, toc=toc, fonts=font_faces({model["theme"]["heading_font"], model["theme"]["body_font"]}, "assets/")), encoding="utf-8")
        shutil.copy2(out_html, BUILD / out_html.name)
        pdf_name = f"{slug(model['settings'].get('Brand Name') or 'brochure')}-{ed['key']}.pdf"
        if not args.no_pdf:
            overflow = render_pdf(out_html, DIST / "downloads" / pdf_name)
            for o in overflow:
                warn(f"PDF '{ed['key']}': text too long and cut off in: {o}. Shorten it in the workbook.")
            print(f"PDF  {pdf_name}  ({len(pages)} pages)")
        out_html.unlink()
        if ed["web"]:
            downloads.append({"label": ed["label"], "href": f"downloads/{pdf_name}", "pages": len(pages)})

    # ---- Website ----------------------------------------------------------
    site_projects = [{k: v for k, v in p.items() if k not in ("reference",)} for p in model["projects"]]
    filters = {
        "client_type": sorted({p["client_type"] for p in site_projects if p["client_type"]}),
        "sector": sorted({p["sector"] for p in site_projects if p["sector"]}),
    }
    (DIST / "index.html").write_text(env.get_template("site.html.j2").render(
        m=model, downloads=downloads, filters=filters,
        projects_json=Markup(json.dumps(site_projects).replace("</", "<\\/")),
        fonts=font_faces({model["theme"]["heading_font"], model["theme"]["body_font"]}, "assets/"),
    ), encoding="utf-8")
    (DIST / ".nojekyll").write_text("")
    (DIST / "robots.txt").write_text("User-agent: *\nAllow: /\n")

    # ---- Unused photos -----------------------------------------------------
    unused = sorted(n for n in images.index if n not in images.used and not n.endswith(".txt"))
    for n in unused:
        warn(f"Photo '{n}' is not used – check its name (see Instructions tab, item 4)")

    # ---- Archive ------------------------------------------------------------
    if args.archive:
        try:
            from zoneinfo import ZoneInfo
            now = dt.datetime.now(ZoneInfo("America/Denver"))
        except Exception:
            now = dt.datetime.now()
        dest = ARCHIVE / now.strftime("%Y-%m-%d_%H%M")
        dest.mkdir(parents=True, exist_ok=True)
        shutil.copy2(DATA, dest / DATA.name)
        for pdf in (DIST / "downloads").glob("*.pdf"):
            shutil.copy2(pdf, dest / pdf.name)
        print("Archived to", dest.relative_to(ROOT))

    # ---- Local preview ------------------------------------------------------
    if args.preview:
        pv = ROOT / "preview"
        if pv.exists():
            shutil.rmtree(pv)
        shutil.copytree(DIST, pv / "website")
        for pdf in (DIST / "downloads").glob("*.pdf"):
            shutil.copy2(pdf, pv / pdf.name)
        (pv / "README.txt").write_text(
            f"Preview built {model['built']} from brochure_data.xlsx – NOT published.\n"
            "PDFs: open directly.  Website: open website/index.html in a browser (map needs internet).\n"
            "This folder is replaced by every preview and is never uploaded to GitHub.\n")
        print("Preview written to", pv.relative_to(ROOT))

    # ---- Report -----------------------------------------------------------
    report = [f"Build {model['built']}", f"Projects published: {len(model['projects'])}",
              f"Draft mode: {'ON' if model['draft'] else 'off'}", f"Warnings: {len(WARNINGS)}", ""] + [f"- {w}" for w in WARNINGS]
    (OUTPUT / "report.txt").write_text("\n".join(report))
    if args.preview:
        shutil.copy2(OUTPUT / "report.txt", ROOT / "preview" / "build-report.txt")
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a") as f:
            f.write("## Brochure build report\n\n" + "\n".join(report[:4]) + "\n\n")
            f.write("\n".join(f"- {w}" for w in WARNINGS) or "No warnings.")
    print("\n".join(report))


if __name__ == "__main__":
    main()
