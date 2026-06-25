#!/usr/bin/env python3
"""
Generate an Arabic grammar lesson webpage from a Word document.

Usage:
    python3 generate_lesson.py <input.docx> [output.html]

The script parses headings, body text, Arabic text, and images from the
.docx file and produces a premium dark-themed HTML page with:
  - 3D hero with floating Arabic letters
  - Responsive layout for PC, Mac, iPhone, iPad
  - Audio pronunciation on hover (Web Speech API)
  - Smooth scroll animations
  - Embedded images (base64, self-contained)

Handles both:
  - Documents with proper Word heading styles (H1, H2, H3)
  - Documents with numbered section patterns (1. Title, 2.1 Subtitle)

Re-run whenever the Word document is updated.
"""

import sys
import os
import zipfile
import base64
import re
import html as html_mod
from xml.etree import ElementTree as ET

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
}

ARABIC_RE = re.compile(r'[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿]')
ARABIC_WORD_RE = re.compile(
    r'([؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿ً-ٰۖ-ۜ]+'
    r'(?:\s+[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿ً-ٰۖ-ۜ]+)*)'
)
RE_H1_NUM = re.compile(r'^(\d+)\.\s+(.+)$')
RE_H2_NUM = re.compile(r'^(\d+\.\d+)\s+(.+)$')
RE_EXERCISE = re.compile(r'^Exercise\s+\d+', re.I)
RE_EXAMPLE_LINE = re.compile(
    r'^[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿ً-ٰ\s]+'
    r'\s*\(.+\)\s*[—–\-]\s*.+$'
)
RE_FILL_ARROW = re.compile(r'→\s*___')
RE_BLANK_LINE = re.compile(r'^(He|She|I|We|You|They):\s+___')


def detect_arabic(text):
    return bool(ARABIC_RE.search(text))


def make_speakable(text):
    def replacer(m):
        ar = m.group(1)
        escaped = html_mod.escape(ar, quote=True)
        return f'<span class="speakable" data-ar="{escaped}" tabindex="0">{escaped}</span>'
    return ARABIC_WORD_RE.sub(replacer, html_mod.escape(text))


def extract_docx(docx_path):
    with zipfile.ZipFile(docx_path, 'r') as z:
        rels_xml = z.read('word/_rels/document.xml.rels')
        rels_tree = ET.fromstring(rels_xml)
        rid_to_target = {}
        for rel in rels_tree:
            rid = rel.get('Id')
            target = rel.get('Target', '')
            rtype = rel.get('Type', '')
            if 'image' in rtype:
                rid_to_target[rid] = target

        images = {}
        for rid, target in rid_to_target.items():
            img_path = f'word/{target}' if not target.startswith('/') else target.lstrip('/')
            try:
                img_data = z.read(img_path)
                ext = os.path.splitext(target)[1].lower().lstrip('.')
                mime = f'image/{ext}' if ext != 'jpg' else 'image/jpeg'
                b64 = base64.b64encode(img_data).decode('ascii')
                images[rid] = f'data:{mime};base64,{b64}'
            except KeyError:
                pass

        doc_xml = z.read('word/document.xml')
        doc_tree = ET.fromstring(doc_xml)

    body = doc_tree.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    content = []
    wns = NS['w']

    def parse_para(para):
        """Parse a single w:p element into a content dict."""
        style = ''
        ppr = para.find(f'{{{wns}}}pPr')
        if ppr is not None:
            ps = ppr.find(f'{{{wns}}}pStyle')
            if ps is not None:
                style = ps.get(f'{{{wns}}}val', '')

        texts = []
        para_images = []
        is_rtl = False
        is_bold = False

        for run in para.findall(f'{{{wns}}}r'):
            rpr = run.find(f'{{{wns}}}rPr')
            if rpr is not None:
                rtl = rpr.find(f'{{{wns}}}rtl')
                if rtl is not None and rtl.get(f'{{{wns}}}val') == '1':
                    is_rtl = True
                lang = rpr.find(f'{{{wns}}}lang')
                if lang is not None and lang.get(f'{{{wns}}}bidi', '').startswith('ar'):
                    is_rtl = True
                b = rpr.find(f'{{{wns}}}b')
                if b is not None and b.get(f'{{{wns}}}val', '1') != '0':
                    is_bold = True

            t = run.find(f'{{{wns}}}t')
            if t is not None and t.text:
                texts.append(t.text)

            drawing = run.find(f'.//{{{wns}}}drawing')
            if drawing is not None:
                blip = drawing.find(f'.//{{{NS["a"]}}}blip')
                if blip is not None:
                    embed = blip.get(f'{{{NS["r"]}}}embed')
                    if embed and embed in images:
                        para_images.append(images[embed])

        full_text = ''.join(texts).strip()
        if not full_text and not para_images:
            return None

        if style.startswith('Heading 1'):
            return {'type': 'h1', 'text': full_text, 'images': para_images, 'rtl': is_rtl, 'bold': is_bold}
        elif style.startswith('Heading 2'):
            return {'type': 'h2', 'text': full_text, 'images': para_images, 'rtl': is_rtl, 'bold': is_bold}
        elif style.startswith('Heading 3'):
            return {'type': 'h3', 'text': full_text, 'images': para_images, 'rtl': is_rtl, 'bold': is_bold}
        else:
            return {'type': 'p', 'text': full_text, 'images': para_images, 'rtl': is_rtl, 'bold': is_bold}

    def parse_table(tbl):
        """Parse a w:tbl element into a table content dict."""
        rows = []
        for tr in tbl.findall(f'{{{wns}}}tr'):
            cells = []
            for tc in tr.findall(f'{{{wns}}}tc'):
                cell_texts = []
                for t_el in tc.iter(f'{{{wns}}}t'):
                    if t_el.text:
                        cell_texts.append(t_el.text)
                cells.append(' '.join(cell_texts).strip())
            rows.append(cells)
        if not rows:
            return None
        return {'type': 'table', 'rows': rows, 'text': '', 'images': [], 'rtl': False, 'bold': False}

    # Iterate ALL direct children of body in document order
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p':
            item = parse_para(child)
            if item:
                content.append(item)
        elif tag == 'tbl':
            item = parse_table(child)
            if item:
                content.append(item)

    return content


def classify_content(content):
    """Detect headings, examples, exercises from plain paragraphs."""
    has_real_headings = any(item['type'] in ('h1', 'h2', 'h3') for item in content)
    if has_real_headings:
        return content

    classified = []
    doc_title = None
    doc_subtitle = None

    for i, item in enumerate(content):
        if item['type'] != 'p' or not item['text']:
            classified.append(item)
            continue

        text = item['text'].strip()

        if doc_title is None and len(text) < 80 and not detect_arabic(text):
            doc_title = text
            classified.append({**item, 'type': 'doc_title'})
            continue

        if doc_subtitle is None and doc_title and len(text) < 100 and not detect_arabic(text) and len(classified) <= 2:
            doc_subtitle = text
            classified.append({**item, 'type': 'doc_subtitle'})
            continue

        if RE_H1_NUM.match(text):
            classified.append({**item, 'type': 'h1'})
            continue

        if RE_H2_NUM.match(text):
            classified.append({**item, 'type': 'h2'})
            continue

        if RE_EXERCISE.match(text):
            classified.append({**item, 'type': 'exercise_heading'})
            continue

        if RE_EXAMPLE_LINE.match(text):
            classified.append({**item, 'type': 'example'})
            continue

        if RE_FILL_ARROW.search(text) or RE_BLANK_LINE.match(text):
            classified.append({**item, 'type': 'exercise_item'})
            continue

        if text.startswith('•') or text.startswith('-') or text.startswith('–'):
            classified.append({**item, 'type': 'bullet'})
            continue

        # Short non-sentence lines as section labels
        if (len(text) < 60 and not text.endswith('.')
                and not detect_arabic(text)
                and not RE_BLANK_LINE.match(text)
                and i > 2):
            prev_types = [c['type'] for c in classified[-2:]]
            if 'section_label' not in prev_types:
                classified.append({**item, 'type': 'section_label'})
                continue

        classified.append(item)

    return classified


def render_text(text):
    if detect_arabic(text):
        return make_speakable(text)
    return html_mod.escape(text)


def generate_html(content, title="Arabic Grammar Lesson"):
    content = classify_content(content)

    doc_title = None
    doc_subtitle = None
    for item in content:
        if item['type'] == 'doc_title':
            doc_title = item['text']
        elif item['type'] == 'doc_subtitle':
            doc_subtitle = item['text']

    if doc_title:
        title = doc_title

    # Build sections from H1 headings
    sections = []
    current = None
    idx = 0

    for item in content:
        if item['type'] in ('doc_title', 'doc_subtitle'):
            continue
        if item['type'] == 'h1':
            if current:
                sections.append(current)
            idx += 1
            current = {'title': item['text'], 'subtitle': '', 'blocks': [], 'idx': idx, 'images': item.get('images', [])}
        elif current is None:
            idx += 1
            current = {'title': doc_title or title, 'subtitle': doc_subtitle or '', 'blocks': [], 'idx': idx, 'images': []}
            current['blocks'].append(item)
        else:
            if item['type'] == 'p' and not current['subtitle'] and not current['blocks']:
                current['subtitle'] = item['text']
            else:
                current['blocks'].append(item)

    if current:
        sections.append(current)

    nav_links = ''.join(
        f'<li><a href="#section-{s["idx"]}">{html_mod.escape(s["title"][:40])}</a></li>'
        for s in sections
    )

    body_parts = []
    for s in sections:
        sid = f'section-{s["idx"]}'
        bg = 'var(--bg-section)' if s['idx'] % 2 == 0 else 'var(--bg-deep)'
        bh = []
        in_example = False
        in_exercise = False

        for item in s['blocks']:
            t = item['type']
            text = item.get('text', '')
            imgs = item.get('images', [])

            if in_example and t != 'example':
                bh.append('</div>')
                in_example = False

            if t == 'h2':
                if in_exercise:
                    bh.append('</div>')
                    in_exercise = False
                bh.append(f'<h3 class="lesson-h2 reveal">{render_text(text)}</h3>')

            elif t == 'h3':
                bh.append(f'<h4 class="lesson-h3 reveal">{render_text(text)}</h4>')

            elif t == 'section_label':
                bh.append(f'<h4 class="lesson-section-label reveal">{render_text(text)}</h4>')

            elif t == 'exercise_heading':
                if in_exercise:
                    bh.append('</div>')
                bh.append(f'<div class="exercise-block reveal">')
                bh.append(f'<h4 class="exercise-title">{render_text(text)}</h4>')
                in_exercise = True

            elif t == 'exercise_item':
                bh.append(f'<div class="exercise-item reveal">{render_text(text)}</div>')

            elif t == 'table':
                rows = item.get('rows', [])
                if rows:
                    bh.append('<div class="lesson-table-wrap reveal"><table class="lesson-table">')
                    for ri, row in enumerate(rows):
                        tag = 'th' if ri == 0 else 'td'
                        wrap = 'thead' if ri == 0 else ('tbody' if ri == 1 else '')
                        if ri == 0:
                            bh.append('<thead><tr>')
                        elif ri == 1:
                            bh.append('</thead><tbody><tr>')
                        else:
                            bh.append('<tr>')
                        for cell in row:
                            rendered = render_text(cell) if cell else '&nbsp;'
                            bh.append(f'<{tag}>{rendered}</{tag}>')
                        bh.append('</tr>')
                    bh.append('</tbody></table></div>')

            elif t == 'example':
                if not in_example:
                    bh.append('<div class="example-block reveal">')
                    in_example = True
                bh.append(f'<div class="example-line">{render_text(text)}</div>')

            elif t == 'bullet':
                clean = re.sub(r'^[•\-–]\s*', '', text).strip()
                bh.append(f'<div class="lesson-bullet reveal"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')

            elif t == 'p' and text:
                if text.startswith('•') or text.startswith('-'):
                    clean = re.sub(r'^[•\-–]\s*', '', text).strip()
                    bh.append(f'<div class="lesson-bullet reveal"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')
                else:
                    bh.append(f'<p class="lesson-p reveal">{render_text(text)}</p>')

            for img_src in imgs:
                bh.append(f'<div class="lesson-img reveal"><img src="{img_src}" alt="Lesson illustration" loading="lazy"/></div>')

        if in_example:
            bh.append('</div>')
        if in_exercise:
            bh.append('</div>')

        # Section header images
        section_imgs = ''
        for img_src in s.get('images', []):
            section_imgs += f'<div class="lesson-img reveal"><img src="{img_src}" alt="Lesson illustration" loading="lazy"/></div>'

        sub = f'<p class="section-desc">{html_mod.escape(s["subtitle"])}</p>' if s['subtitle'] else ''

        body_parts.append(f'''
    <section id="{sid}" style="background:{bg}">
      <div class="section-inner">
        <div class="section-header reveal">
          <div class="section-eyebrow">Lesson {s["idx"]}</div>
          <h2 class="section-title">{render_text(s["title"])}</h2>
          {sub}
        </div>
        {section_imgs}
        <div class="lesson-content">
          {''.join(bh)}
        </div>
      </div>
    </section>''')

    sections_body = ''.join(body_parts)

    return f'''<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=5.0">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="mobile-web-app-capable" content="yes">
  <title>{html_mod.escape(title)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Amiri:wght@400;700&family=Cormorant+Garamond:wght@400;500;600;700&family=Inter:wght@300;400;500;600;700&family=Noto+Naskh+Arabic:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    *, *::before, *::after {{ margin: 0; padding: 0; box-sizing: border-box; }}
    :root {{
      --bg-deep: #0B0B1A;
      --bg-section: #10102A;
      --bg-card: rgba(255,255,255,0.04);
      --glass: rgba(255,255,255,0.06);
      --glass-border: rgba(255,255,255,0.1);
      --gold: #C5943A;
      --gold-light: #E8C880;
      --teal: #2DD4BF;
      --blue: #60A5FA;
      --purple: #A78BFA;
      --rose: #FB7185;
      --text: #E8E8F0;
      --text-dim: rgba(255,255,255,0.5);
      --text-dimmer: rgba(255,255,255,0.3);
    }}
    html {{ scroll-behavior: smooth; }}
    body {{
      font-family: 'Inter', sans-serif;
      background: var(--bg-deep);
      color: var(--text);
      overflow-x: hidden;
      -webkit-font-smoothing: antialiased;
      -webkit-text-size-adjust: 100%;
    }}

    /* NAV */
    nav {{
      position: fixed; top: 0; left: 0; right: 0; z-index: 1000;
      padding: 0.9rem 1.5rem;
      display: flex; justify-content: space-between; align-items: center;
      transition: background 0.4s, backdrop-filter 0.4s;
    }}
    nav.scrolled {{
      background: rgba(11,11,26,0.9);
      backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
      border-bottom: 1px solid var(--glass-border);
    }}
    .nav-brand {{
      font-family: 'Cormorant Garamond', serif;
      font-size: 1.4rem; font-weight: 600; color: var(--text);
      text-decoration: none; display: flex; align-items: center; gap: 0.4rem;
    }}
    .nav-brand .ar {{ font-family: 'Amiri', serif; color: var(--gold); font-size: 1.2rem; }}
    .nav-links {{
      display: flex; gap: 0.25rem; list-style: none; align-items: center; flex-wrap: wrap;
    }}
    .nav-links a {{
      font-size: 0.8rem; font-weight: 500; color: var(--text-dim);
      text-decoration: none; padding: 0.4rem 0.75rem; border-radius: 8px;
      transition: color 0.2s, background 0.2s; white-space: nowrap;
    }}
    .nav-links a:hover {{ color: var(--text); background: var(--glass); }}
    .mobile-menu-btn {{
      display: none; background: none; border: none;
      color: var(--text); font-size: 1.4rem; cursor: pointer; padding: 0.25rem;
    }}

    /* HERO */
    .hero {{
      min-height: 100vh; min-height: 100dvh;
      display: flex; flex-direction: column; justify-content: center; align-items: center;
      text-align: center; padding: 5rem 1.5rem 3rem; position: relative; overflow: hidden;
    }}
    #heroCanvas {{
      position: absolute; top: 0; left: 0; width: 100%; height: 100%; pointer-events: none;
    }}
    .floating-letters {{
      position: absolute; top: 0; left: 0; width: 100%; height: 100%;
      pointer-events: none; z-index: 1; perspective: 800px;
    }}
    .float-letter {{
      position: absolute; font-family: 'Amiri', serif;
      color: rgba(197,148,58,0.08);
      animation: floatLetter 20s ease-in-out infinite; transform-style: preserve-3d;
    }}
    @keyframes floatLetter {{
      0%,100% {{ transform: translateY(0) rotateY(0) rotateX(0); }}
      25% {{ transform: translateY(-30px) rotateY(45deg) rotateX(10deg); }}
      50% {{ transform: translateY(-15px) rotateY(90deg) rotateX(-5deg); }}
      75% {{ transform: translateY(-40px) rotateY(135deg) rotateX(15deg); }}
    }}
    .hero-content {{ position: relative; z-index: 2; }}
    .hero-badge {{
      display: inline-flex; align-items: center; gap: 0.5rem;
      background: var(--glass); border: 1px solid var(--glass-border);
      padding: 0.4rem 1rem; border-radius: 100px;
      font-size: 0.7rem; font-weight: 500; color: var(--gold-light);
      margin-bottom: 1.5rem; backdrop-filter: blur(10px); -webkit-backdrop-filter: blur(10px);
    }}
    .badge-dot {{ width: 6px; height: 6px; background: var(--teal); border-radius: 50%; animation: pulse 2s ease-in-out infinite; }}
    @keyframes pulse {{ 0%,100% {{ opacity:1; }} 50% {{ opacity:0.4; }} }}
    .hero-calligraphy {{
      font-family: 'Amiri', serif;
      font-size: clamp(3.5rem,11vw,8rem); font-weight: 700;
      direction: rtl; line-height: 1.2;
      background: linear-gradient(135deg, var(--gold-light), var(--gold), #D4A574);
      -webkit-background-clip: text; -webkit-text-fill-color: transparent;
      background-clip: text; margin-bottom: 0.5rem;
      opacity: 0; transform: translateY(30px); animation: fadeUp 1s 0.3s ease forwards;
    }}
    .hero-subtitle {{
      font-family: 'Cormorant Garamond', serif;
      font-size: clamp(1.25rem,3vw,2rem); font-weight: 500;
      color: var(--text); max-width: 600px; line-height: 1.4; margin-bottom: 0.75rem;
      opacity: 0; transform: translateY(20px); animation: fadeUp 0.8s 0.7s ease forwards;
    }}
    .hero-body {{
      font-size: 1rem; color: var(--text-dim); max-width: 480px;
      line-height: 1.7; margin-bottom: 2rem;
      opacity: 0; transform: translateY(20px); animation: fadeUp 0.8s 0.9s ease forwards;
    }}
    .btn {{
      padding: 0.85rem 2rem; border-radius: 10px; font-size: 0.95rem;
      font-weight: 600; cursor: pointer; transition: transform 0.2s, box-shadow 0.2s;
      font-family: 'Inter', sans-serif; border: none; text-decoration: none;
      display: inline-flex; align-items: center; gap: 0.5rem;
      -webkit-tap-highlight-color: transparent;
    }}
    .btn:hover {{ transform: translateY(-2px); }}
    .btn:focus-visible {{ outline: 2px solid var(--teal); outline-offset: 2px; }}
    .btn-gold {{
      background: linear-gradient(135deg, var(--gold), #D4A574);
      color: var(--bg-deep); box-shadow: 0 4px 20px rgba(197,148,58,0.3);
    }}
    .hero-actions {{
      display: flex; gap: 1rem; flex-wrap: wrap; justify-content: center;
      opacity: 0; transform: translateY(20px); animation: fadeUp 0.8s 1.1s ease forwards;
    }}
    @keyframes fadeUp {{ to {{ opacity:1; transform:translateY(0); }} }}

    /* SECTIONS */
    section {{ padding: 5rem 1.5rem; }}
    .section-inner {{ max-width: 900px; margin: 0 auto; }}
    .section-header {{ text-align: center; margin-bottom: 3rem; }}
    .section-eyebrow {{
      font-size: 0.65rem; font-weight: 700; letter-spacing: 0.15em;
      text-transform: uppercase; color: var(--gold); margin-bottom: 0.5rem;
    }}
    .section-title {{
      font-family: 'Cormorant Garamond', serif;
      font-size: clamp(1.75rem,4vw,2.75rem); font-weight: 600;
      margin-bottom: 0.75rem; line-height: 1.2;
    }}
    .section-desc {{
      font-size: 1rem; color: var(--text-dim); max-width: 560px;
      margin: 0 auto; line-height: 1.7;
    }}

    /* LESSON CONTENT */
    .lesson-content {{ max-width: 800px; margin: 0 auto; }}
    .lesson-h2 {{
      font-family: 'Cormorant Garamond', serif;
      font-size: clamp(1.35rem,2.5vw,1.75rem); font-weight: 600;
      margin: 2.5rem 0 1rem; padding-bottom: 0.5rem;
      border-bottom: 1px solid rgba(197,148,58,0.15);
      color: var(--gold-light);
    }}
    .lesson-h3 {{
      font-family: 'Cormorant Garamond', serif;
      font-size: clamp(1.1rem,2vw,1.35rem); font-weight: 600;
      margin: 2rem 0 0.75rem; color: var(--teal);
    }}
    .lesson-section-label {{
      font-family: 'Cormorant Garamond', serif;
      font-size: 1.15rem; font-weight: 600;
      margin: 2rem 0 0.75rem; color: var(--blue);
      padding-left: 0.75rem;
      border-left: 3px solid var(--blue);
    }}
    .lesson-p {{
      font-size: 1rem; color: var(--text-dim); line-height: 1.75;
      margin-bottom: 1rem;
    }}
    .lesson-bullet {{
      display: flex; gap: 0.75rem; align-items: flex-start;
      margin-bottom: 0.75rem; font-size: 1rem; color: var(--text-dim); line-height: 1.7;
    }}
    .bullet-dot {{
      width: 6px; height: 6px; min-width: 6px; background: var(--gold);
      border-radius: 50%; margin-top: 0.55rem;
    }}
    .lesson-img {{
      margin: 1.5rem 0; border-radius: 12px; overflow: hidden;
      border: 1px solid var(--glass-border); background: var(--bg-card);
    }}
    .lesson-img img {{
      width: 100%; height: auto; display: block; transition: transform 0.3s;
    }}
    .lesson-img:hover img {{ transform: scale(1.02); }}

    /* TABLES */
    .lesson-table-wrap {{
      margin: 1.5rem 0;
      border-radius: 12px;
      overflow: hidden;
      border: 1px solid var(--glass-border);
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
    }}
    .lesson-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.95rem;
    }}
    .lesson-table thead th {{
      background: rgba(197,148,58,0.15);
      color: var(--gold-light);
      font-weight: 600;
      font-size: 0.8rem;
      letter-spacing: 0.03em;
      text-align: left;
      padding: 0.75rem 1rem;
      border-bottom: 2px solid rgba(197,148,58,0.25);
      white-space: nowrap;
    }}
    .lesson-table tbody td {{
      padding: 0.65rem 1rem;
      border-bottom: 1px solid rgba(255,255,255,0.04);
      color: var(--text-dim);
      vertical-align: middle;
    }}
    .lesson-table tbody tr:hover {{
      background: rgba(255,255,255,0.02);
    }}
    .lesson-table tbody td:first-child {{
      font-family: 'Noto Naskh Arabic', 'Amiri', serif;
      font-size: 1.5rem;
      color: var(--text);
      direction: rtl;
      text-align: center;
      width: 80px;
    }}
    .lesson-table tbody tr:last-child td {{
      border-bottom: none;
    }}

    /* EXAMPLE BLOCK */
    .example-block {{
      background: var(--bg-card);
      border: 1px solid var(--glass-border);
      border-left: 3px solid var(--gold);
      border-radius: 10px;
      padding: 1.25rem 1.5rem;
      margin: 1.25rem 0;
    }}
    .example-line {{
      font-size: 1.05rem; line-height: 2;
      color: var(--text);
      padding: 0.35rem 0;
      border-bottom: 1px solid rgba(255,255,255,0.04);
      direction: ltr;
    }}
    .example-line:last-child {{ border-bottom: none; }}

    /* EXERCISE BLOCK */
    .exercise-block {{
      background: rgba(167,139,250,0.05);
      border: 1px solid rgba(167,139,250,0.15);
      border-radius: 12px;
      padding: 1.5rem;
      margin: 1.5rem 0;
    }}
    .exercise-title {{
      font-family: 'Cormorant Garamond', serif;
      font-size: 1.2rem; font-weight: 600;
      color: var(--purple); margin-bottom: 0.75rem;
    }}
    .exercise-item {{
      font-size: 0.95rem; color: var(--text-dim); line-height: 1.8;
      padding: 0.3rem 0 0.3rem 1rem;
      border-left: 2px solid rgba(167,139,250,0.2);
      margin-bottom: 0.4rem;
      font-family: 'Inter', sans-serif;
    }}

    /* SPEAKABLE ARABIC */
    .speakable {{
      font-family: 'Noto Naskh Arabic', 'Amiri', serif;
      color: var(--gold-light); cursor: pointer;
      padding: 0.05em 0.15em; border-radius: 4px;
      transition: background 0.2s, color 0.2s;
      direction: rtl; unicode-bidi: isolate;
    }}
    .speakable:hover {{
      background: rgba(197,148,58,0.15); color: #fff;
    }}
    .speakable.speaking {{
      background: rgba(45,212,191,0.15); color: var(--teal);
    }}

    /* SPEAKING INDICATOR */
    .speaking-indicator {{
      position: fixed; bottom: 1.5rem; right: 1.5rem;
      background: rgba(197,148,58,0.9); color: var(--bg-deep);
      padding: 0.5rem 1rem; border-radius: 100px;
      font-size: 0.75rem; font-weight: 600;
      display: flex; align-items: center; gap: 0.4rem;
      opacity: 0; transform: translateY(10px);
      transition: opacity 0.3s, transform 0.3s;
      z-index: 999; pointer-events: none;
    }}
    .speaking-indicator.show {{ opacity: 1; transform: translateY(0); }}
    .sound-bars {{ display: flex; gap: 2px; align-items: center; height: 12px; }}
    .sound-bar {{
      width: 2.5px; background: var(--bg-deep); border-radius: 2px;
      animation: soundBar 0.6s ease-in-out infinite alternate;
    }}
    .sound-bar:nth-child(1) {{ height: 3px; animation-delay: 0s; }}
    .sound-bar:nth-child(2) {{ height: 6px; animation-delay: 0.15s; }}
    .sound-bar:nth-child(3) {{ height: 10px; animation-delay: 0.3s; }}
    .sound-bar:nth-child(4) {{ height: 5px; animation-delay: 0.45s; }}
    @keyframes soundBar {{ to {{ height: 12px; }} }}

    /* SCROLL REVEAL */
    .reveal {{
      opacity: 0; transform: translateY(30px);
      transition: opacity 0.6s ease, transform 0.6s ease;
    }}
    .reveal.visible {{ opacity: 1; transform: translateY(0); }}

    /* FOOTER */
    footer {{
      padding: 2.5rem 1.5rem; border-top: 1px solid var(--glass-border); text-align: center;
    }}
    .footer-brand {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.2rem;
      font-weight: 600; margin-bottom: 0.4rem;
    }}
    .footer-brand .ar {{ font-family: 'Amiri', serif; color: var(--gold); }}
    .footer-text {{ font-size: 0.75rem; color: var(--text-dimmer); }}

    /* RESPONSIVE */
    @media (max-width: 768px) {{
      .nav-links {{ display: none; }}
      .nav-links.open {{
        display: flex; flex-direction: column; position: absolute;
        top: 100%; left: 0; right: 0;
        background: rgba(11,11,26,0.95); backdrop-filter: blur(20px);
        -webkit-backdrop-filter: blur(20px);
        padding: 1rem; border-bottom: 1px solid var(--glass-border);
      }}
      .mobile-menu-btn {{ display: block; }}
      section {{ padding: 3.5rem 1rem; }}
      .lesson-img {{ border-radius: 8px; }}
      .example-block {{ padding: 1rem; }}
      .exercise-block {{ padding: 1rem; }}
    }}

    @media (prefers-reduced-motion: reduce) {{
      *, *::before, *::after {{
        animation-duration: 0.01ms !important;
        transition-duration: 0.01ms !important;
      }}
      .reveal, .float-letter {{ opacity: 1; transform: none; }}
    }}

    @supports (padding: env(safe-area-inset-bottom)) {{
      footer {{ padding-bottom: calc(2.5rem + env(safe-area-inset-bottom)); }}
      .speaking-indicator {{ bottom: calc(1.5rem + env(safe-area-inset-bottom)); }}
    }}
  </style>
</head>
<body>

  <div class="speaking-indicator" id="speakingIndicator">
    <div class="sound-bars">
      <div class="sound-bar"></div><div class="sound-bar"></div>
      <div class="sound-bar"></div><div class="sound-bar"></div>
    </div>
    Speaking...
  </div>

  <nav id="mainNav">
    <a href="#" class="nav-brand"><span class="ar">نحو</span> Nahw</a>
    <button class="mobile-menu-btn" id="menuBtn" aria-label="Menu">&#9776;</button>
    <ul class="nav-links" id="navLinks">
      {nav_links}
    </ul>
  </nav>

  <section class="hero" id="hero">
    <canvas id="heroCanvas"></canvas>
    <div class="floating-letters" id="floatingLetters"></div>
    <div class="hero-content">
      <div class="hero-badge"><span class="badge-dot"></span> Interactive Arabic Grammar</div>
      <div class="hero-calligraphy">عِلمُ النَّحو</div>
      <h1 class="hero-subtitle">{html_mod.escape(title)}</h1>
      <p class="hero-body">Hover over Arabic text to hear pronunciation. Scroll to explore each topic with images and explanations.</p>
      <div class="hero-actions">
        <a href="#section-1" class="btn btn-gold">Start Learning</a>
      </div>
    </div>
  </section>

  {sections_body}

  <footer>
    <div class="footer-brand"><span class="ar">نحو</span> Nahw</div>
    <div class="footer-text">Arabic grammar lesson &mdash; generated from document content.</div>
  </footer>

  <script>
    const isMobile = /iPhone|iPad|iPod|Android/i.test(navigator.userAgent);
    const prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    const nav = document.getElementById('mainNav');
    const menuBtn = document.getElementById('menuBtn');
    const navLinks = document.getElementById('navLinks');
    window.addEventListener('scroll', () => {{
      nav.classList.toggle('scrolled', window.scrollY > 40);
      document.querySelectorAll('.reveal:not(.visible)').forEach(el => {{
        if (el.getBoundingClientRect().top < window.innerHeight + 50) el.classList.add('visible');
      }});
    }}, {{ passive: true }});
    menuBtn.addEventListener('click', () => navLinks.classList.toggle('open'));
    navLinks.addEventListener('click', () => navLinks.classList.remove('open'));

    if (!prefersReduced) {{
      const canvas = document.getElementById('heroCanvas');
      const ctx = canvas.getContext('2d');
      let w, h, particles = [];
      function resize() {{ w = canvas.width = canvas.offsetWidth; h = canvas.height = canvas.offsetHeight; }}
      resize(); window.addEventListener('resize', resize);
      const pCount = isMobile ? 30 : 60;
      for (let i = 0; i < pCount; i++) {{
        particles.push({{ x: Math.random()*w, y: Math.random()*h, vx: (Math.random()-0.5)*0.3, vy: (Math.random()-0.5)*0.3, r: Math.random()*2+0.5, alpha: Math.random()*0.3+0.05 }});
      }}
      function draw() {{
        ctx.clearRect(0,0,w,h);
        particles.forEach(p => {{
          p.x+=p.vx; p.y+=p.vy;
          if(p.x<0)p.x=w; if(p.x>w)p.x=0; if(p.y<0)p.y=h; if(p.y>h)p.y=0;
          ctx.beginPath(); ctx.arc(p.x,p.y,p.r,0,Math.PI*2);
          ctx.fillStyle=`rgba(197,148,58,${{p.alpha}})`; ctx.fill();
        }});
        if(!isMobile) {{ particles.forEach((a,i) => {{ particles.slice(i+1).forEach(b => {{ const dx=a.x-b.x,dy=a.y-b.y,d=Math.sqrt(dx*dx+dy*dy); if(d<150){{ ctx.beginPath();ctx.moveTo(a.x,a.y);ctx.lineTo(b.x,b.y);ctx.strokeStyle=`rgba(197,148,58,${{0.03*(1-d/150)}})`;ctx.lineWidth=0.5;ctx.stroke(); }} }}); }}); }}
        requestAnimationFrame(draw);
      }}
      draw();
      const container = document.getElementById('floatingLetters');
      ['ع','ن','ك','ب','م','ل','ف','ق','ح','س','ر','و'].slice(0, isMobile?6:12).forEach((l,i) => {{
        const el = document.createElement('span');
        el.className='float-letter'; el.textContent=l;
        el.style.fontSize=(Math.random()*50+25)+'px';
        el.style.left=(Math.random()*90+5)+'%'; el.style.top=(Math.random()*80+10)+'%';
        el.style.animationDelay=(i*1.7)+'s'; el.style.animationDuration=(18+Math.random()*10)+'s';
        container.appendChild(el);
      }});
    }}

    let speechReady=false, arabicVoice=null;
    if('speechSynthesis' in window) {{
      const loadVoices=()=>{{ const v=speechSynthesis.getVoices(); arabicVoice=v.find(x=>x.lang.startsWith('ar'))||null; speechReady=true; }};
      speechSynthesis.onvoiceschanged=loadVoices; loadVoices();
    }}
    function speak(text,el) {{
      if(!speechReady||!('speechSynthesis' in window))return;
      speechSynthesis.cancel();
      const u=new SpeechSynthesisUtterance(text); u.lang='ar-SA';
      if(arabicVoice)u.voice=arabicVoice; u.rate=0.8;
      const ind=document.getElementById('speakingIndicator');
      ind.classList.add('show'); if(el)el.classList.add('speaking');
      u.onend=()=>{{ind.classList.remove('show');if(el)el.classList.remove('speaking');}};
      u.onerror=()=>{{ind.classList.remove('show');if(el)el.classList.remove('speaking');}};
      setTimeout(()=>ind.classList.remove('show'),3000);
      speechSynthesis.speak(u);
    }}
    document.querySelectorAll('.speakable').forEach(el=>{{
      let t; el.addEventListener('mouseenter',()=>{{t=setTimeout(()=>speak(el.dataset.ar,el),250);}});
      el.addEventListener('mouseleave',()=>clearTimeout(t));
      el.addEventListener('click',()=>speak(el.dataset.ar,el));
    }});
    requestAnimationFrame(()=>{{
      document.querySelectorAll('.reveal').forEach(el=>{{
        if(el.getBoundingClientRect().top<window.innerHeight+50)el.classList.add('visible');
      }});
    }});
  </script>
</body>
</html>'''


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 generate_lesson.py <input.docx> [output.html]")
        sys.exit(1)

    docx_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else 'lesson.html'

    if not os.path.exists(docx_path):
        print(f"Error: File not found: {docx_path}")
        sys.exit(1)

    print(f"Parsing {docx_path}...")
    content = extract_docx(docx_path)
    print(f"  Found {len(content)} content blocks")

    h1_titles = [c['text'] for c in content if c['type'] == 'h1']
    title = ' & '.join(h1_titles) if h1_titles else 'Arabic Grammar Lesson'

    print(f"Generating {output_path}...")
    html_output = generate_html(content, title)

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html_output)

    size_kb = os.path.getsize(output_path) / 1024
    print(f"  Written {size_kb:.0f} KB")
    print(f"Done! Open {output_path} in a browser.")


if __name__ == '__main__':
    main()
