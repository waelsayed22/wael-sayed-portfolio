"""Build Product 5: Polyglot 90-Day Language Mastery OS (6-Tab Excel + Interactive Offline Study Plan Generator App + PDF Guide + 1280x720 Cover)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "output" / "gumroad" / "05_Polyglot_Language_Study_OS"

THIN_BORDER = Side(border_style="thin", color="E2E8F0")
CELL_BORDER = Border(left=THIN_BORDER, right=THIN_BORDER, top=THIN_BORDER, bottom=THIN_BORDER)


def style_header(ws: Any, row: int, start_col: int, end_col: int, fill_hex: str) -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col in range(start_col, end_col + 1):
        c = ws.cell(row=row, column=col)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER
    ws.row_dimensions[row].height = 28


def set_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_banner(ws: Any, title: str, subtitle: str, end_col: int, bg_hex: str, accent_hex: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name="Calibri", size=18, bold=True, color=accent_hex)
    c1.fill = PatternFill("solid", fgColor=bg_hex)
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name="Calibri", size=10.5, italic=True, color="475569")
    c2.fill = PatternFill("solid", fgColor=bg_hex)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22


def build_excel(out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # 1. Start Here
    ws_start = wb.active
    ws_start.title = "Start Here"
    ws_start.views.sheetView[0].showGridLines = False
    add_banner(
        ws_start,
        "Polyglot 90-Day Language Mastery & Immersion OS",
        "Consistent, joyful daily language progress — paired with your interactive Study Plan Generator HTML app.",
        6,
        "F5F3FF",
        "5B21B6",
    )
    set_widths(ws_start, {1: 4, 2: 26, 3: 68, 4: 18, 5: 18, 6: 18})

    intro_steps = [
        ("1. Generate Your Plan", "Double-click 'Polyglot_Study_Plan_Generator.html' to build a tailored 12-week plan based on your target language, level, and daily minutes."),
        ("2. Follow the 12-Week Map", "Track your weekly milestones in '12-Week Roadmap' — built around Comprehensible Input, Shadowing, and Active Recall."),
        ("3. Log Daily Minutes", "Record quick 15–60 minute sessions in 'Daily Immersion Log'. Your Dashboard charts update automatically."),
        ("4. Collect Useful Phrases", "Save real sentences you actually want to say inside 'Vocabulary Vault' instead of memorizing dry word lists."),
    ]
    for idx, (h, d) in enumerate(intro_steps, start=4):
        ws_start.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=6)
        ch = ws_start.cell(row=idx, column=2, value=h)
        ch.font = Font(bold=True, color="5B21B6", size=11)
        ch.fill = PatternFill("solid", fgColor="EDE9FE")
        ch.border = CELL_BORDER
        ch.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        cd = ws_start.cell(row=idx, column=3, value=d)
        cd.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        for col in range(3, 7):
            ws_start.cell(row=idx, column=col).border = CELL_BORDER
        ws_start.row_dimensions[idx].height = 36

    # 2. Dashboard
    ws_dash = wb.create_sheet("Master Dashboard")
    ws_dash.views.sheetView[0].showGridLines = False
    add_banner(ws_dash, "Language Mastery Dashboard", "Live study hours, roadmap progress, and skill balance across your languages.", 7, "F5F3FF", "5B21B6")
    set_widths(ws_dash, {1: 3, 2: 24, 3: 18, 4: 4, 5: 24, 6: 18, 7: 18})

    kpis = [
        (4, 2, "Total Immersion Hours", "=SUM('Daily Immersion Log'!E5:E300)/60", "0.0"),
        (4, 5, "Total Study Sessions", "=COUNTA('Daily Immersion Log'!A5:A300)", "0"),
        (6, 2, "Weeks Completed", '=COUNTIF(\'12-Week Roadmap\'!F5:F16,"Completed")', "0"),
        (6, 5, "Roadmap Progress %", '=COUNTIF(\'12-Week Roadmap\'!F5:F16,"Completed")/12', "0%"),
        (8, 2, "Phrases Collected", "=COUNTA('Vocabulary Vault'!A5:A300)", "0"),
        (8, 5, "Phrases Mastered", '=COUNTIF(\'Vocabulary Vault\'!E5:E300,"Mastered")', "0"),
    ]
    for r, c, lbl, fml, fmt in kpis:
        lc = ws_dash.cell(row=r, column=c, value=lbl)
        lc.font = Font(bold=True, color="475569")
        lc.fill = PatternFill("solid", fgColor="F8FAFC")
        lc.border = CELL_BORDER
        lc.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        vc = ws_dash.cell(row=r, column=c + 1, value=fml)
        vc.font = Font(size=14, bold=True, color="5B21B6")
        vc.fill = PatternFill("solid", fgColor="F5F3FF")
        vc.number_format = fmt
        vc.border = CELL_BORDER
        vc.alignment = Alignment(horizontal="right", vertical="center")
        ws_dash.row_dimensions[r].height = 28

    ws_dash.cell(row=11, column=2, value="Skill Area")
    ws_dash.cell(row=11, column=3, value="Minutes Logged")
    style_header(ws_dash, 11, 2, 3, "5B21B6")
    skills = ["Listening", "Reading", "Speaking", "Writing", "Vocabulary / SRS"]
    for idx, sk in enumerate(skills, start=12):
        ws_dash.cell(row=idx, column=2, value=sk).border = CELL_BORDER
        cm = ws_dash.cell(row=idx, column=3, value=f"=SUMIF('Daily Immersion Log'!C5:C300,B{idx},'Daily Immersion Log'!E5:E300)")
        cm.number_format = "#,##0"
        cm.border = CELL_BORDER

    chart1 = BarChart()
    chart1.title = "Study Balance by Skill (Minutes)"
    data_ref = Reference(ws_dash, min_col=3, min_row=11, max_row=16)
    cats_ref = Reference(ws_dash, min_col=2, min_row=12, max_row=16)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.legend = None
    chart1.width = 14
    chart1.height = 8
    ws_dash.add_chart(chart1, "E11")

    # 3. 12-Week Roadmap
    ws_map = wb.create_sheet("12-Week Roadmap")
    add_banner(ws_map, "12-Week Polyglot Immersion Roadmap", "Each phase blends enjoyable input with gentle speaking and writing output.", 6, "F5F3FF", "5B21B6")
    map_headers = ["Week", "Phase", "Primary Focus", "Weekly Target (Min)", "Key Milestone", "Status"]
    for idx, h in enumerate(map_headers, start=1):
        ws_map.cell(row=4, column=idx, value=h)
    style_header(ws_map, 4, 1, 6, "5B21B6")
    set_widths(ws_map, {1: 10, 2: 20, 3: 32, 4: 18, 5: 34, 6: 15})
    ws_map.freeze_panes = "A5"

    roadmap_rows = [
        ("Week 1", "Phase 1: Sound & Hook", "Alphabet, pronunciation & daily audio habit", 150, "Shadow 5 short native clips cleanly", "Completed"),
        ("Week 2", "Phase 1: Sound & Hook", "High-frequency survival phrases (top 150)", 180, "Record a 30-second self-intro", "Completed"),
        ("Week 3", "Phase 1: Sound & Hook", "Micro-reading with audio transcripts", 180, "Finish 3 graded mini-stories", "In Progress"),
        ("Week 4", "Phase 2: Core Momentum", "Everyday verbs & present/past storytelling", 210, "Write 5 short daily journal lines", "Planned"),
        ("Week 5", "Phase 2: Core Momentum", "Topic binge (food, travel, work, hobbies)", 210, "Watch 2 native YouTube videos with subs", "Planned"),
        ("Week 6", "Phase 2: Core Momentum", "Spaced repetition cleanup & 500-word check", 210, "Hit 500 active phrases in Vault", "Planned"),
        ("Week 7", "Phase 3: Real Input", "Short podcasts & natural speed listening", 240, "Understand gist of a 10-min podcast", "Planned"),
        ("Week 8", "Phase 3: Real Input", "Opinion connectors & natural reactions", 240, "Speak 3 minutes uninterrupted on a topic", "Planned"),
        ("Week 9", "Phase 3: Real Input", "Graded chapter book or news summaries", 240, "Summarize 3 articles in target language", "Planned"),
        ("Week 10", "Phase 4: Real World", "Tutor / language exchange conversations", 270, "Complete two 20-min live chats", "Planned"),
        ("Week 11", "Phase 4: Real World", "Error journal & tricky grammar polish", 270, "Fix top 10 recurring mistakes", "Planned"),
        ("Week 12", "Phase 4: Real World", "Full immersion day & celebration review", 300, "Record 5-min reflection & compare to Wk 2", "Planned"),
    ]
    dv_wstat = DataValidation(type="list", formula1='"Planned,In Progress,Completed"', allow_blank=True)
    ws_map.add_data_validation(dv_wstat)
    dv_wstat.add("F5:F16")
    for idx, row_vals in enumerate(roadmap_rows, start=5):
        for c_i, val in enumerate(row_vals, start=1):
            c = ws_map.cell(row=idx, column=c_i, value=val)
            c.border = CELL_BORDER
    ws_map.conditional_formatting.add("F5:F16", CellIsRule(operator="equal", formula=['"Completed"'], fill=PatternFill("solid", fgColor="DCFCE7"), font=Font(color="166534", bold=True)))
    ws_map.conditional_formatting.add("F5:F16", CellIsRule(operator="equal", formula=['"In Progress"'], fill=PatternFill("solid", fgColor="EDE9FE"), font=Font(color="5B21B6", bold=True)))

    # 4. Daily Immersion Log
    ws_log = wb.create_sheet("Daily Immersion Log")
    add_banner(ws_log, "Daily Immersion Log", "Even 15 minutes counts. Log what you enjoyed today.", 6, "F5F3FF", "5B21B6")
    log_headers = ["Date", "Language", "Skill Focus", "Resource Used", "Minutes", "Quick Takeaway"]
    for idx, h in enumerate(log_headers, start=1):
        ws_log.cell(row=4, column=idx, value=h)
    style_header(ws_log, 4, 1, 6, "5B21B6")
    set_widths(ws_log, {1: 13, 2: 14, 3: 18, 4: 28, 5: 11, 6: 34})
    ws_log.freeze_panes = "A5"
    dv_skill = DataValidation(type="list", formula1='"Listening,Reading,Speaking,Writing,Vocabulary / SRS"', allow_blank=True)
    dv_lang = DataValidation(type="list", formula1='"German,English,Arabic,Spanish,French,Japanese,Other"', allow_blank=True)
    ws_log.add_data_validation(dv_skill)
    ws_log.add_data_validation(dv_lang)
    dv_skill.add("C5:C300")
    dv_lang.add("B5:B300")

    today = dt.date(2026, 11, 28)
    samples = [
        (today - dt.timedelta(days=3), "German", "Listening", "Easy German Podcast #312", 25, "Picked up 6 natural filler phrases"),
        (today - dt.timedelta(days=2), "German", "Reading", "150 Short Stories — Ch. 14", 20, "Smooth reading without dictionary"),
        (today - dt.timedelta(days=1), "Spanish", "Vocabulary / SRS", "Anki Core 500 Deck", 15, "92% recall rate today"),
        (today, "German", "Speaking", "Shadowing DW Nicos Weg clip", 20, "Much cleaner vowel rhythm"),
    ]
    for offset, row_vals in enumerate(samples):
        r = 5 + offset
        for c_i, val in enumerate(row_vals, start=1):
            c = ws_log.cell(row=r, column=c_i, value=val)
            c.border = CELL_BORDER
            if c_i == 1:
                c.number_format = "yyyy-mm-dd"

    # 5. Vocabulary Vault
    ws_voc = wb.create_sheet("Vocabulary Vault")
    add_banner(ws_voc, "Sentence & Phrase Vault", "Collect useful real-life sentences instead of isolated words.", 6, "F5F3FF", "5B21B6")
    voc_headers = ["Phrase / Word", "Language", "Meaning", "Real Example Sentence", "Mastery", "Context Tag"]
    for idx, h in enumerate(voc_headers, start=1):
        ws_voc.cell(row=4, column=idx, value=h)
    style_header(ws_voc, 4, 1, 6, "5B21B6")
    set_widths(ws_voc, {1: 24, 2: 13, 3: 24, 4: 38, 5: 13, 6: 16})
    ws_voc.freeze_panes = "A5"
    dv_mast = DataValidation(type="list", formula1='"New,Reviewing,Mastered"', allow_blank=True)
    ws_voc.add_data_validation(dv_mast)
    dv_mast.add("E5:E300")
    ws_voc.append(["Es kommt darauf an", "German", "It depends", "Es kommt darauf an, wie viel Zeit wir haben.", "Mastered", "Conversation"])
    ws_voc.append(["Poco a poco", "Spanish", "Little by little", "Poco a poco se llega lejos.", "Reviewing", "Idioms"])

    # 6. Curated Language Resources
    ws_res = wb.create_sheet("Curated Resources")
    add_banner(ws_res, "Curated Free & High-Impact Language Resources", "Vetted tools, channels, readers, and audio hubs across 6 major languages.", 5, "F5F3FF", "5B21B6")
    res_headers = ["Language", "Resource Name", "Best For", "Cost", "URL"]
    for idx, h in enumerate(res_headers, start=1):
        ws_res.cell(row=4, column=idx, value=h)
    style_header(ws_res, 4, 1, 5, "5B21B6")
    set_widths(ws_res, {1: 14, 2: 28, 3: 32, 4: 12, 5: 38})
    resources = [
        ("German", "DW Learn German (Nicos Weg)", "Structured A1–B1 video course", "Free", "https://learngerman.dw.com"),
        ("German", "Easy German (YouTube & Podcast)", "Real street interviews with dual subs", "Free", "https://www.easygerman.org"),
        ("German", "Deutsch Lesen & Adjektivdeklination", "Short-story reading & A2 grammar", "Free", "https://deutsch-lesen.vercel.app"),
        ("English", "BBC Learning English", "Pronunciation, 6-Minute English & C1 news", "Free", "https://www.bbc.co.uk/learningenglish"),
        ("English", "YouGlish", "Hear any word in real YouTube context", "Free", "https://youglish.com"),
        ("Arabic", "Al Jazeera Learning Arabic", "MSA news reading + vowelized texts", "Free", "https://learning.aljazeera.net"),
        ("Arabic", "Playaling", "Interactive subtitled dialect & MSA clips", "Free", "https://playaling.com"),
        ("Spanish", "Dreaming Spanish", "Comprehensible input videos A1–C1", "Freemium", "https://www.dreamingspanish.com"),
        ("Spanish", "Radio Ambulante / Jiveworld", "Latin American storytelling with transcripts", "Free", "https://radioambulante.org"),
        ("French", "TV5MONDE Apprendre", "Interactive video exercises A1–B2", "Free", "https://apprendre.tv5monde.com"),
        ("French", "InnerFrench Podcast", "Slow, natural French for B1–B2", "Free", "https://innerfrench.com"),
        ("Japanese", "Tae Kim's Guide to Japanese", "Clear practical grammar from scratch", "Free", "https://guidetojapanese.org"),
        ("Japanese", "NHK World Easy Japanese", "Audio lessons & simple news", "Free", "https://www3.nhk.or.jp/nhkworld/en/learnjapanese/"),
        ("All Languages", "Anki (Spaced Repetition)", "Flashcards with audio & sentence mining", "Free (PC/Web)", "https://apps.ankiweb.net"),
        ("All Languages", "Forvo", "Native speaker pronunciation dictionary", "Free", "https://forvo.com"),
        ("All Languages", "Tatoeba", "Millions of real example sentences", "Free", "https://tatoeba.org"),
    ]
    for r_vals in resources:
        ws_res.append(list(r_vals))

    xlsx_path = out_dir / "Polyglot_90_Day_Study_Planner.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path


def write_generator_html(out_dir: Path) -> Path:
    """Create the interactive standalone Polyglot Study Plan Generator & Immersion Timer HTML app."""
    html = """<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Polyglot 90-Day Study Plan Generator &amp; Resource Vault</title>
<style>
  :root {
    --bg: #f6f4ff;
    --card: #ffffff;
    --border: #ddd6fe;
    --text: #0f172a;
    --muted: #475569;
    --accent: #5b21b6;
    --accent-soft: #ede9fe;
  }
  :root[data-theme="dark"] {
    --bg: #0f1021;
    --card: #171932;
    --border: #2e2a5c;
    --text: #f8fafc;
    --muted: #cbd5e1;
    --accent: #a78bfa;
    --accent-soft: rgba(167, 139, 250, 0.16);
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0; overflow-x: clip;
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    background: var(--bg); color: var(--text); line-height: 1.55;
  }
  .wrap { max-width: 1140px; margin: 0 auto; padding: 1.25rem; }
  .topbar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.75rem; margin-bottom: 1.25rem; }
  .btn {
    min-height: 44px; padding: 0.55rem 1rem; border-radius: 10px;
    border: 1px solid var(--border); background: var(--card); color: var(--text);
    font-weight: 600; cursor: pointer; font-size: 0.9rem; touch-action: manipulation;
  }
  .btn-primary { background: var(--accent); color: #ffffff; border-color: transparent; }
  :root[data-theme="dark"] .btn-primary { color: #1e1b4b; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 340px), 1fr)); gap: 1.25rem; align-items: start; }
  .card { background: var(--card); border: 1px solid var(--border); border-radius: 16px; padding: 1.25rem; min-width: 0; }
  .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 0.75rem; }
  label { display: block; font-size: 0.82rem; font-weight: 700; color: var(--muted); margin-bottom: 0.25rem; }
  select, input {
    width: 100%; min-height: 44px; padding: 0.5rem 0.75rem; border-radius: 8px;
    border: 1px solid var(--border); background: var(--card); color: var(--text); font-size: 16px;
  }
  .split-bar { display: flex; height: 14px; border-radius: 999px; overflow: hidden; margin-block: 0.65rem; background: var(--accent-soft); }
  .split-seg { height: 100%; }
  .phase-card { border: 1px solid var(--border); border-radius: 12px; padding: 0.9rem 1rem; margin-bottom: 0.75rem; background: var(--card); }
  .tag { display: inline-block; padding: 0.15rem 0.55rem; border-radius: 999px; background: var(--accent-soft); color: var(--accent); font-size: 0.78rem; font-weight: 700; }
  .res-item { display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; padding: 0.65rem 0; border-bottom: 1px solid var(--border); flex-wrap: wrap; }
  .res-item:last-child { border-bottom: none; }
  a { color: var(--accent); font-weight: 600; text-decoration: none; }
  a:hover { text-decoration: underline; }
  @media print {
    .no-print { display: none !important; }
    body { background: #ffffff !important; color: #0f172a !important; }
    .grid { display: block; }
    .card, .phase-card { border-color: #cbd5e1 !important; box-shadow: none !important; margin-bottom: 1rem; }
  }
</style>
</head>
<body>
<div class="wrap">
  <header class="topbar no-print">
    <div>
      <h1 style="margin:0;font-size:1.3rem;">Polyglot 90-Day Study Plan Generator</h1>
      <span style="color:var(--muted);font-size:0.88rem;">Build a realistic, motivating 12-week language routine with curated free resources &amp; focus timer.</span>
    </div>
    <div style="display:flex;gap:0.5rem;flex-wrap:wrap;">
      <button type="button" class="btn" id="themeBtn">Toggle Theme</button>
      <button type="button" class="btn" id="exportMdBtn">Download Plan (.md)</button>
      <button type="button" class="btn btn-primary" onclick="window.print()">Print / Save PDF</button>
    </div>
  </header>

  <main class="grid">
    <!-- Left Controls + Timer -->
    <div style="display:grid;gap:1.25rem;" class="no-print">
      <section class="card" aria-label="Study Plan Settings">
        <h2 style="margin:0 0 0.85rem;font-size:1.1rem;">1. Customize Your 90-Day Plan</h2>
        <div class="form-grid">
          <div>
            <label for="langSelect">Target Language</label>
            <select id="langSelect">
              <option value="German">German</option>
              <option value="English">English</option>
              <option value="Arabic">Arabic</option>
              <option value="Spanish">Spanish</option>
              <option value="French">French</option>
              <option value="Japanese">Japanese</option>
            </select>
          </div>
          <div>
            <label for="levelSelect">Current -> Goal Level</label>
            <select id="levelSelect">
              <option value="A0-A2">Beginner (0 -> A2)</option>
              <option value="A2-B1">Elementary (A2 -> B1)</option>
              <option value="B1-B2">Intermediate (B1 -> B2)</option>
              <option value="B2-C1">Upper-Int (B2 -> C1)</option>
            </select>
          </div>
          <div>
            <label for="minsSelect">Daily Time Budget</label>
            <select id="minsSelect">
              <option value="15">15 min / day (Busy)</option>
              <option value="30" selected>30 min / day (Steady)</option>
              <option value="45">45 min / day (Focused)</option>
              <option value="60">60 min / day (Deep)</option>
              <option value="90">90 min / day (Intensive)</option>
            </select>
          </div>
          <div>
            <label for="goalSelect">Main Focus</label>
            <select id="goalSelect">
              <option value="Conversation">Conversation &amp; Travel</option>
              <option value="Career">Career &amp; Remote Work</option>
              <option value="Reading">Books, Media &amp; Culture</option>
              <option value="Exam">CEFR / Certificate Exam</option>
            </select>
          </div>
        </div>
      </section>

      <section class="card" aria-label="Immersion Focus Timer">
        <h2 style="margin:0 0 0.45rem;font-size:1.1rem;">2. Daily Focus Timer</h2>
        <p style="margin:0 0 0.75rem;color:var(--muted);font-size:0.88rem;">Run a calm 20-minute immersion sprint without checking the clock.</p>
        <div style="font-size:2.4rem;font-weight:800;color:var(--accent);letter-spacing:0.03em;" id="timerDisplay">20:00</div>
        <div style="display:flex;gap:0.5rem;flex-wrap:wrap;margin-top:0.75rem;">
          <button type="button" class="btn btn-primary" id="startTimerBtn">Start</button>
          <button type="button" class="btn" id="pauseTimerBtn">Pause</button>
          <button type="button" class="btn" id="resetTimerBtn">Reset</button>
        </div>
      </section>

      <section class="card" aria-label="Curated Language Resources">
        <h2 style="margin:0 0 0.5rem;font-size:1.1rem;">3. Best Free Resources for <span id="resLangLabel">German</span></h2>
        <div id="resourcesList"></div>
      </section>
    </div>

    <!-- Generated Plan Output -->
    <section class="card" aria-label="Generated 12-Week Study Plan">
      <div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:0.5rem;">
        <h2 style="margin:0;font-size:1.25rem;" id="planTitle">Your 90-Day German Plan (A0 -> A2)</h2>
        <span class="tag" id="planHoursTag">45 hrs / 90 days</span>
      </div>
      <p style="color:var(--muted);margin:0.4rem 0 0.9rem;font-size:0.92rem;" id="planSubtitle"></p>

      <div style="margin-bottom:1.1rem;">
        <strong style="font-size:0.9rem;">Daily Routine Breakdown (<span id="dailyMinsLabel">30</span> min/day)</strong>
        <div class="split-bar" id="splitBar"></div>
        <div id="splitLegend" style="display:flex;flex-wrap:wrap;gap:0.65rem 1rem;font-size:0.85rem;"></div>
      </div>

      <h3 style="margin:1rem 0 0.6rem;font-size:1rem;">12-Week Phased Roadmap</h3>
      <div id="phasesContainer"></div>
    </section>
  </main>
</div>

<script>
(function () {
  const RESOURCES = {
    German: [
      { name: 'DW Nicos Weg (A1–B1)', note: 'Free video course + exercises', url: 'https://learngerman.dw.com' },
      { name: 'Easy German', note: 'Real street interviews with dual subtitles', url: 'https://www.easygerman.org' },
      { name: 'Deutsch Lesen', note: 'Short-story reading & comprehension', url: 'https://deutsch-lesen.vercel.app' },
      { name: 'Anki + Forvo', note: 'Sentence flashcards & native audio', url: 'https://forvo.com' }
    ],
    English: [
      { name: 'BBC Learning English', note: '6-Minute English, grammar & news', url: 'https://www.bbc.co.uk/learningenglish' },
      { name: 'YouGlish', note: 'Hear any word in natural YouTube clips', url: 'https://youglish.com' },
      { name: 'Tatoeba', note: 'Real example sentences', url: 'https://tatoeba.org' }
    ],
    Arabic: [
      { name: 'Al Jazeera Learning Arabic', note: 'Vowelized MSA articles & quizzes', url: 'https://learning.aljazeera.net' },
      { name: 'Playaling', note: 'Subtitled real-world MSA & dialect clips', url: 'https://playaling.com' },
      { name: 'Forvo Arabic', note: 'Native pronunciation checks', url: 'https://forvo.com' }
    ],
    Spanish: [
      { name: 'Dreaming Spanish', note: 'Comprehensible input videos A1–C1', url: 'https://www.dreamingspanish.com' },
      { name: 'Radio Ambulante', note: 'Storytelling audio + Spanish transcripts', url: 'https://radioambulante.org' },
      { name: 'SpanishDict', note: 'Verb drills & natural examples', url: 'https://www.spanishdict.com' }
    ],
    French: [
      { name: 'TV5MONDE Apprendre', note: 'Interactive news & video tasks', url: 'https://apprendre.tv5monde.com' },
      { name: 'InnerFrench Podcast', note: 'Clear intermediate spoken French', url: 'https://innerfrench.com' },
      { name: 'Forvo French', note: 'Native pronunciation checks', url: 'https://forvo.com' }
    ],
    Japanese: [
      { name: "Tae Kim's Grammar Guide", note: 'Clear step-by-step Japanese grammar', url: 'https://guidetojapanese.org' },
      { name: 'NHK World Easy Japanese', note: 'Audio lessons & simple news', url: 'https://www3.nhk.or.jp/nhkworld/en/learnjapanese/' },
      { name: 'Jisho.org', note: 'Fast kanji & example sentence lookup', url: 'https://jisho.org' }
    ]
  };

  const SPLITS = {
    Conversation: [
      { label: 'Listening & Audio', pct: 35, color: '#5b21b6' },
      { label: 'Speaking & Shadowing', pct: 30, color: '#0f766e' },
      { label: 'Active Vocab (SRS)', pct: 25, color: '#2563eb' },
      { label: 'Reading / Notes', pct: 10, color: '#d97706' }
    ],
    Career: [
      { label: 'Reading & Domain Terms', pct: 30, color: '#5b21b6' },
      { label: 'Speaking & Clarity', pct: 25, color: '#0f766e' },
      { label: 'Writing & Emails', pct: 25, color: '#2563eb' },
      { label: 'Listening', pct: 20, color: '#d97706' }
    ],
    Reading: [
      { label: 'Graded / Real Reading', pct: 45, color: '#5b21b6' },
      { label: 'Audio + Transcripts', pct: 25, color: '#0f766e' },
      { label: 'Sentence Vault (SRS)', pct: 20, color: '#2563eb' },
      { label: 'Short Summaries', pct: 10, color: '#d97706' }
    ],
    Exam: [
      { label: 'Past Papers & Tasks', pct: 30, color: '#5b21b6' },
      { label: 'Listening & Reading', pct: 30, color: '#0f766e' },
      { label: 'Timed Writing / Speaking', pct: 25, color: '#2563eb' },
      { label: 'Grammar & Vocab Fixes', pct: 15, color: '#d97706' }
    ]
  };

  const el = (id) => document.getElementById(id);

  function buildPhases(lang, level, goal, mins) {
    const weeklyHrs = ((mins * 7) / 60).toFixed(1);
    return [
      {
        weeks: 'Weeks 1–3 • Sound & Rhythm',
        milestone: `Build a stress-free ${mins}-minute daily habit in ${lang} (${weeklyHrs} hrs/week).`,
        actions: [
          'Train your ear on slow, clear native audio with matching transcripts.',
          'Collect 100–150 high-frequency phrases you would actually say in real life.',
          'Shadow 2 minutes of native audio aloud each day for clean rhythm.'
        ]
      },
      {
        weeks: 'Weeks 4–6 • Core Momentum',
        milestone: `Move from translating word-by-word toward recognizing full ${level} patterns.`,
        actions: [
          `Focus on ${goal.toLowerCase()} topics (work, daily life, stories, or exam themes).`,
          'Write 4–6 short natural sentences every other day and review corrections.',
          'Re-listen to Week 1–2 clips and notice how effortless they now sound.'
        ]
      },
      {
        weeks: 'Weeks 7–9 • Comprehensible Immersion',
        milestone: 'Read and listen to longer native content without reaching for a dictionary every line.',
        actions: [
          'Read 1 graded story or short article every two days, saving only useful sentences.',
          'Practice 3-minute solo monologues summarizing what you read or watched.',
          'Do a mid-point review of your top 5 recurring grammar slip-ups.'
        ]
      },
      {
        weeks: 'Weeks 10–12 • Real-World Confidence',
        milestone: `Put your ${lang} into real action and measure 90-day progress.`,
        actions: [
          'Hold short live exchanges, voice notes, or timed mock tasks twice a week.',
          'Turn passive vocabulary into active speech by reusing 10 saved phrases weekly.',
          'Record a 5-minute reflection in ' + lang + ' and compare it with Week 1!'
        ]
      }
    ];
  }

  let latestMarkdown = '';

  function render() {
    const lang = el('langSelect').value;
    const level = el('levelSelect').value;
    const mins = Number(el('minsSelect').value);
    const goal = el('goalSelect').value;

    const totalHours = Math.round((mins * 90) / 60);
    el('planTitle').textContent = `Your 90-Day ${lang} Plan (${level.replace('-', ' -> ')})`;
    el('planHoursTag').textContent = `${totalHours} hrs / 90 days`;
    el('planSubtitle').textContent = `Tailored for ${mins} minutes/day focused on ${goal}.`;
    el('dailyMinsLabel').textContent = String(mins);
    el('resLangLabel').textContent = lang;

    const split = SPLITS[goal] || SPLITS.Conversation;
    const bar = el('splitBar');
    const legend = el('splitLegend');
    bar.innerHTML = '';
    legend.innerHTML = '';
    split.forEach((s) => {
      const seg = document.createElement('div');
      seg.className = 'split-seg';
      seg.style.width = s.pct + '%';
      seg.style.background = s.color;
      bar.appendChild(seg);

      const m = Math.max(1, Math.round((mins * s.pct) / 100));
      const item = document.createElement('span');
      item.innerHTML = `<strong style="color:${s.color}">●</strong> ${s.label}: <strong>${m} min</strong> (${s.pct}%)`;
      legend.appendChild(item);
    });

    const phases = buildPhases(lang, level, goal, mins);
    const cont = el('phasesContainer');
    cont.innerHTML = '';
    let md = `# 90-Day ${lang} Study Plan (${level.replace('-', ' -> ')})\\nDaily Budget: ${mins} min/day (${totalHours} hours total) | Focus: ${goal}\\n\\n`;

    phases.forEach((p) => {
      const card = document.createElement('div');
      card.className = 'phase-card';
      card.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:0.4rem;">
          <strong style="color:var(--accent);">${p.weeks}</strong>
        </div>
        <div style="font-size:0.92rem;font-weight:600;margin:0.25rem 0 0.45rem;">${p.milestone}</div>
        <ul style="margin:0;padding-left:1.2rem;font-size:0.9rem;color:var(--muted);">
          ${p.actions.map((a) => `<li>${a}</li>`).join('')}
        </ul>
      `;
      cont.appendChild(card);
      md += `## ${p.weeks}\\n${p.milestone}\\n` + p.actions.map((a) => `- ${a}`).join('\\n') + '\\n\\n';
    });
    latestMarkdown = md;

    const resList = el('resourcesList');
    resList.innerHTML = '';
    (RESOURCES[lang] || RESOURCES.German).forEach((r) => {
      const row = document.createElement('div');
      row.className = 'res-item';
      row.innerHTML = `<div><strong>${r.name}</strong><div style="font-size:0.84rem;color:var(--muted);">${r.note}</div></div><a href="${r.url}" target="_blank" rel="noopener noreferrer">Open -></a>`;
      resList.appendChild(row);
    });
  }

  ['langSelect', 'levelSelect', 'minsSelect', 'goalSelect'].forEach((id) => {
    el(id).addEventListener('change', render);
  });

  el('themeBtn').addEventListener('click', () => {
    const cur = document.documentElement.getAttribute('data-theme');
    document.documentElement.setAttribute('data-theme', cur === 'dark' ? 'light' : 'dark');
  });

  el('exportMdBtn').addEventListener('click', () => {
    const blob = new Blob([latestMarkdown], { type: 'text/markdown' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `90-day-${el('langSelect').value.toLowerCase()}-study-plan.md`;
    a.click();
  });

  // Pomodoro Timer
  let secsLeft = 20 * 60;
  let timerId = null;
  function updateTimer() {
    const mm = String(Math.floor(secsLeft / 60)).padStart(2, '0');
    const ss = String(secsLeft % 60).padStart(2, '0');
    el('timerDisplay').textContent = `${mm}:${ss}`;
  }
  el('startTimerBtn').addEventListener('click', () => {
    if (timerId) return;
    timerId = setInterval(() => {
      if (secsLeft > 0) { secsLeft -= 1; updateTimer(); }
      else { clearInterval(timerId); timerId = null; }
    }, 1000);
  });
  el('pauseTimerBtn').addEventListener('click', () => {
    clearInterval(timerId); timerId = null;
  });
  el('resetTimerBtn').addEventListener('click', () => {
    clearInterval(timerId); timerId = null; secsLeft = 20 * 60; updateTimer();
  });

  render();
})();
</script>
</body>
</html>
"""
    html_path = out_dir / "Polyglot_Study_Plan_Generator.html"
    html_path.write_text(html, encoding="utf-8")
    return html_path


def render_cover_and_guide(out_dir: Path) -> None:
    cover_html = """<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  body {
    margin: 0; width: 1280px; height: 720px; overflow: hidden;
    font-family: 'Segoe UI', system-ui, sans-serif;
    background: linear-gradient(135deg, #f5f3ff 0%, #ffffff 50%, #ecfdf5 100%);
    display: flex; align-items: center; justify-content: center; padding: 52px; box-sizing: border-box;
  }
  .card {
    width: 100%; height: 100%; background: rgba(255,255,255,0.95);
    border: 3px solid #5b21b6; border-radius: 28px; padding: 50px 58px; box-sizing: border-box;
    display: flex; flex-direction: column; justify-content: space-between;
    box-shadow: 0 24px 60px rgba(91,33,182,0.14);
  }
  .badge-row { display: flex; gap: 12px; flex-wrap: wrap; }
  .badge { background: #5b21b6; color: #fff; font-weight: 700; font-size: 20px; padding: 10px 22px; border-radius: 999px; }
  .badge-alt { background: #0f766e; }
  h1 { font-size: 52px; line-height: 1.12; color: #0f172a; margin: 22px 0 14px; }
  p { font-size: 25px; line-height: 1.45; color: #475569; margin: 0; max-width: 980px; }
  .footer {
    display: flex; justify-content: space-between; align-items: center;
    border-top: 2px solid #e2e8f0; padding-top: 22px; font-size: 21px; color: #334155; font-weight: 600;
  }
</style></head>
<body>
  <div class="card">
    <div>
      <div class="badge-row">
        <span class="badge">6-TAB EXCEL TRACKER</span>
        <span class="badge badge-alt">+ INTERACTIVE STUDY PLAN GENERATOR APP</span>
      </div>
      <h1>Polyglot 90-Day Language Mastery &amp; Immersion OS</h1>
      <p>Generate a custom 12-week study plan for German, English, Arabic, Spanish, French, or Japanese—complete with curated free resources, focus timer, and sentence vault.</p>
    </div>
    <div class="footer">
      <span>XLSX + Standalone HTML Generator App + Quick-Start PDF</span>
      <span>Crafted by Wael Sayed</span>
    </div>
  </div>
</body></html>"""

    guide_html = """<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  @page { size: A4; margin: 16mm; }
  body { font-family: 'Segoe UI', Arial, sans-serif; color: #1e293b; line-height: 1.55; margin: 0; }
  .hero { background: #f5f3ff; border-left: 5px solid #5b21b6; padding: 16px 20px; border-radius: 8px; margin-bottom: 16px; }
  h1 { margin: 0 0 6px; color: #5b21b6; font-size: 20pt; }
  .box { border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px 15px; margin-bottom: 11px; }
  .box h3 { margin: 0 0 4px; color: #5b21b6; font-size: 11.2pt; }
  .box p { margin: 0; font-size: 9.8pt; }
  .foot { margin-top: 16px; font-size: 9.2pt; color: #475569; border-top: 1px solid #e2e8f0; padding-top: 10px; }
</style></head>
<body>
  <div class="hero">
    <h1>Polyglot 90-Day Language Mastery &amp; Immersion OS</h1>
    <p style="margin:0;color:#475569;font-size:10.5pt;">A realistic, joyful system for learning German, English, Arabic, Spanish, French, or Japanese.</p>
  </div>
  <div class="box"><h3>1. Generate Your Custom 90-Day Plan</h3><p>Double-click <strong>Polyglot_Study_Plan_Generator.html</strong> in any browser. Pick your language, CEFR level, daily time budget (15–90 min), and goal—then print to PDF or export as Markdown.</p></div>
  <div class="box"><h3>2. Log Daily Immersion (Even 15 Minutes)</h3><p>Open <strong>Polyglot_90_Day_Study_Planner.xlsx</strong> and record your daily sessions in <strong>Daily Immersion Log</strong>. Your Master Dashboard tracks total hours and skill balance automatically.</p></div>
  <div class="box"><h3>3. Save Real Sentences, Not Lonely Words</h3><p>Use the <strong>Vocabulary Vault</strong> tab to save practical example sentences with context tags, and mark them New, Reviewing, or Mastered.</p></div>
  <div class="box"><h3>4. Explore Curated Free Resources</h3><p>Both the Excel workbook and the HTML app include vetted free podcasts, graded readers, video courses, and pronunciation tools for 6 languages.</p></div>
  <div class="foot"><strong>Crafted by Wael Sayed</strong> • Waelsayed022@gmail.com • https://wael-sayed-portfolio.vercel.app</div>
</body></html>"""

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720})
        page.set_content(cover_html, wait_until="load")
        page.screenshot(path=str(out_dir / "cover_polyglot_study_os.png"))

        page.set_content(guide_html, wait_until="load")
        page.pdf(path=str(out_dir / "Polyglot_Study_OS_Guide.pdf"), format="A4", print_background=True)
        browser.close()


def main() -> None:
    build_excel(OUT_DIR)
    write_generator_html(OUT_DIR)
    render_cover_and_guide(OUT_DIR)
    print("Built Product 5 bundle in:", OUT_DIR)


if __name__ == "__main__":
    main()
