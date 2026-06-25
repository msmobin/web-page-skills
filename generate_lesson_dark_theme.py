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
        if item.get('type') == 'doc_title':
            doc_title = item['text']
        elif item.get('type') == 'doc_subtitle':
            doc_subtitle = item['text']

    if doc_title:
        title = doc_title

    # Build hierarchical structure: H1 > H2 > content
    hierarchy = []  # list of {title, subtitle, body_blocks, subsections: [{title, blocks}]}
    current_h1 = None
    current_h2 = None

    for item in content:
        t = item['type']
        if t in ('doc_title', 'doc_subtitle'):
            continue

        if t == 'h1':
            if current_h2 and current_h1:
                current_h1['subsections'].append(current_h2)
                current_h2 = None
            if current_h1:
                hierarchy.append(current_h1)
            current_h1 = {'title': item['text'], 'subtitle': '', 'body_blocks': [], 'subsections': [], 'images': item.get('images', [])}
            current_h2 = None
        elif t == 'h2':
            if current_h2 and current_h1:
                current_h1['subsections'].append(current_h2)
            if current_h1 is None:
                current_h1 = {'title': doc_title or title, 'subtitle': doc_subtitle or '', 'body_blocks': [], 'subsections': [], 'images': []}
            current_h2 = {'title': item['text'], 'blocks': [], 'images': item.get('images', [])}
        elif current_h2 is not None:
            current_h2['blocks'].append(item)
        elif current_h1 is not None:
            if not current_h1['subtitle'] and t == 'p' and not current_h1['body_blocks'] and not current_h1['subsections']:
                current_h1['subtitle'] = item['text']
            else:
                current_h1['body_blocks'].append(item)
        else:
            current_h1 = {'title': doc_title or title, 'subtitle': doc_subtitle or '', 'body_blocks': [], 'subsections': [], 'images': []}
            current_h1['body_blocks'].append(item)

    if current_h2 and current_h1:
        current_h1['subsections'].append(current_h2)
    if current_h1:
        hierarchy.append(current_h1)

    def render_blocks(blocks):
        """Render a list of content blocks to HTML."""
        bh = []
        in_example = False
        in_exercise = False
        for item in blocks:
            t = item['type']
            text = item.get('text', '')
            imgs = item.get('images', [])

            if in_example and t != 'example':
                bh.append('</div>')
                in_example = False

            if t == 'h3':
                bh.append(f'<h4 class="lesson-h3">{render_text(text)}</h4>')
            elif t == 'section_label':
                bh.append(f'<h4 class="lesson-section-label">{render_text(text)}</h4>')
            elif t == 'exercise_heading':
                if in_exercise:
                    bh.append('</div>')
                bh.append(f'<div class="exercise-block">')
                bh.append(f'<h4 class="exercise-title">{render_text(text)}</h4>')
                in_exercise = True
            elif t == 'exercise_item':
                bh.append(f'<div class="exercise-item">{render_text(text)}</div>')
            elif t == 'table':
                rows = item.get('rows', [])
                if rows:
                    bh.append('<div class="lesson-table-wrap"><table class="lesson-table">')
                    for ri, row in enumerate(rows):
                        tag = 'th' if ri == 0 else 'td'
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
                    bh.append('<div class="example-block">')
                    in_example = True
                bh.append(f'<div class="example-line">{render_text(text)}</div>')
            elif t == 'bullet':
                clean = re.sub(r'^[•\\-–]\\s*', '', text).strip()
                bh.append(f'<div class="lesson-bullet"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')
            elif t == 'p' and text:
                if text.startswith('•') or text.startswith('-'):
                    clean = re.sub(r'^[•\\-–]\\s*', '', text).strip()
                    bh.append(f'<div class="lesson-bullet"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')
                else:
                    bh.append(f'<p class="lesson-p">{render_text(text)}</p>')

            for img_src in imgs:
                bh.append(f'<div class="lesson-img"><img src="{img_src}" alt="Lesson illustration" loading="lazy"/></div>')

        if in_example:
            bh.append('</div>')
        if in_exercise:
            bh.append('</div>')
        return ''.join(bh)

    # Pre-render all content
    import json as _json

    # Build H1 dashboard cards data
    h1_cards = []
    for si, sec in enumerate(hierarchy):
        body_preview = ''
        for b in sec['body_blocks'][:3]:
            if b.get('text'):
                body_preview = b['text'][:120]
                if len(b['text']) > 120:
                    body_preview += '...'
                break
        if not body_preview and sec['subtitle']:
            body_preview = sec['subtitle']

        h2_count = len(sec['subsections'])
        h1_cards.append({
            'idx': si,
            'title': sec['title'],
            'subtitle': sec.get('subtitle', ''),
            'preview': body_preview,
            'h2_count': h2_count,
        })

    # Build all H2 views and content views as hidden divs
    h2_views = []
    content_views = []

    for si, sec in enumerate(hierarchy):
        # H1 body content (shown when H1 has no subsections, or as intro)
        h1_body_html = render_blocks(sec['body_blocks'])
        for img_src in sec.get('images', []):
            h1_body_html += f'<div class="lesson-img"><img src="{img_src}" alt="" loading="lazy"/></div>'

        # H2 cards for this H1
        h2_cards_html = ''
        for hi, sub in enumerate(sec['subsections']):
            sub_preview = ''
            for b in sub['blocks'][:3]:
                if b.get('text'):
                    sub_preview = b['text'][:120]
                    if len(b['text']) > 120:
                        sub_preview += '...'
                    break
            content_count = len(sub['blocks'])
            sub_title_rendered = render_text(sub['title'])
            sub_preview_rendered = render_text(sub_preview) if sub_preview else ''

            h2_cards_html += f'''
            <div class="card-3d h2-card" onclick="showContent({si},{hi})" tabindex="0"
                 onkeydown="if(event.key==='Enter')showContent({si},{hi})">
              <div class="card-inner">
                <div class="card-num">{hi+1}</div>
                <h3 class="card-title">{sub_title_rendered}</h3>
                <p class="card-preview">{sub_preview_rendered}</p>
                <div class="card-meta">{content_count} items</div>
              </div>
            </div>'''

        h2_views.append({
            'si': si,
            'title': sec['title'],
            'subtitle': sec.get('subtitle', ''),
            'body_html': h1_body_html,
            'cards_html': h2_cards_html,
        })

        # Content views for each H2
        for hi, sub in enumerate(sec['subsections']):
            sub_html = render_blocks(sub['blocks'])
            for img_src in sub.get('images', []):
                sub_html += f'<div class="lesson-img"><img src="{img_src}" alt="" loading="lazy"/></div>'
            content_views.append({
                'si': si,
                'hi': hi,
                'title': sub['title'],
                'parent_title': sec['title'],
                'html': sub_html,
            })

    # Build H2 view divs
    h2_divs = ''
    for v in h2_views:
        si = v['si']
        sub_html = f'<p class="section-subtitle">{html_mod.escape(v["subtitle"])}</p>' if v['subtitle'] else ''
        body_section = f'<div class="h1-body-content">{v["body_html"]}</div>' if v['body_html'] else ''
        h2_divs += f'''
    <div class="view h2-view" id="h2-view-{si}" style="display:none">
      <button class="back-btn" onclick="showDashboard()">&#8592; Back to Dashboard</button>
      <div class="view-header">
        <div class="view-eyebrow">Section {si+1}</div>
        <h2 class="view-title">{render_text(v["title"])}</h2>
        {sub_html}
      </div>
      {body_section}
      <div class="cards-grid h2-grid">
        {v["cards_html"]}
      </div>
    </div>'''

    # Build content view divs
    content_divs = ''
    for v in content_views:
        content_divs += f'''
    <div class="view content-view" id="content-view-{v["si"]}-{v["hi"]}" style="display:none">
      <button class="back-btn" onclick="showH2({v["si"]})">&#8592; Back to {html_mod.escape(v["parent_title"][:30])}</button>
      <div class="view-header">
        <div class="view-eyebrow">{html_mod.escape(v["parent_title"][:40])}</div>
        <h2 class="view-title">{render_text(v["title"])}</h2>
      </div>
      <div class="content-body">
        {v["html"]}
      </div>
    </div>'''

    # Dashboard H1 cards
    dashboard_cards = ''
    for c in h1_cards:
        si = c['idx']
        preview_rendered = render_text(c['preview']) if c['preview'] else ''
        sub_label = f'{c["h2_count"]} topics' if c['h2_count'] > 0 else 'View content'
        onclick = f'showH2({si})' if c['h2_count'] > 0 else f'showH2({si})'
        dashboard_cards += f'''
        <div class="card-3d h1-card" onclick="{onclick}" tabindex="0"
             onkeydown="if(event.key==='Enter'){onclick}">
          <div class="card-inner">
            <div class="card-num">{si+1}</div>
            <h2 class="card-title">{render_text(c["title"])}</h2>
            <p class="card-preview">{preview_rendered}</p>
            <div class="card-meta">{sub_label}</div>
          </div>
        </div>'''

    return f'''<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=5.0">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <title>{html_mod.escape(title)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Amiri:wght@400;700&family=Cormorant+Garamond:wght@400;500;600;700&family=Inter:wght@300;400;500;600;700&family=Noto+Naskh+Arabic:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    *,*::before,*::after {{ margin:0; padding:0; box-sizing:border-box; }}
    :root {{
      --bg: #0B0B1A; --bg2: #10102A; --bg-card: rgba(255,255,255,0.04);
      --glass: rgba(255,255,255,0.06); --glass-border: rgba(255,255,255,0.1);
      --gold: #C5943A; --gold-light: #E8C880; --teal: #2DD4BF;
      --blue: #60A5FA; --purple: #A78BFA; --rose: #FB7185;
      --text: #E8E8F0; --text-dim: rgba(255,255,255,0.5); --text-dimmer: rgba(255,255,255,0.3);
    }}
    html {{ scroll-behavior: smooth; }}
    body {{
      font-family: 'Inter', sans-serif; background: var(--bg); color: var(--text);
      overflow-x: hidden; -webkit-font-smoothing: antialiased; -webkit-text-size-adjust: 100%;
      min-height: 100vh; min-height: 100dvh;
    }}

    /* NAV */
    nav {{
      position: sticky; top: 0; z-index: 100;
      padding: 0.75rem 1.5rem;
      background: rgba(11,11,26,0.9); backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
      border-bottom: 1px solid var(--glass-border);
      display: flex; justify-content: space-between; align-items: center;
    }}
    .nav-brand {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.3rem; font-weight: 600;
      color: var(--text); text-decoration: none; display: flex; align-items: center; gap: 0.4rem;
      cursor: pointer;
    }}
    .nav-brand .ar {{ font-family: 'Amiri', serif; color: var(--gold); font-size: 1.1rem; }}
    .nav-breadcrumb {{
      font-size: 0.75rem; color: var(--text-dimmer); display: flex; align-items: center; gap: 0.4rem;
    }}
    .nav-breadcrumb span {{ cursor: pointer; transition: color 0.2s; }}
    .nav-breadcrumb span:hover {{ color: var(--gold-light); }}

    /* HERO (compact) */
    .hero {{
      text-align: center; padding: 3rem 1.5rem 2rem; position: relative; overflow: hidden;
    }}
    #heroCanvas {{
      position: absolute; top: 0; left: 0; width: 100%; height: 100%; pointer-events: none;
    }}
    .hero-content {{ position: relative; z-index: 2; }}
    .hero-calligraphy {{
      font-family: 'Amiri', serif; font-size: clamp(2.5rem,8vw,5rem); font-weight: 700;
      direction: rtl; line-height: 1.2;
      background: linear-gradient(135deg, var(--gold-light), var(--gold), #D4A574);
      -webkit-background-clip: text; -webkit-text-fill-color: transparent; background-clip: text;
      margin-bottom: 0.25rem;
      opacity: 0; transform: translateY(20px); animation: fadeUp 0.8s 0.2s ease forwards;
    }}
    .hero-title {{
      font-family: 'Cormorant Garamond', serif; font-size: clamp(1.1rem,2.5vw,1.6rem);
      font-weight: 500; color: var(--text-dim); margin-bottom: 0.5rem;
      opacity: 0; transform: translateY(15px); animation: fadeUp 0.7s 0.4s ease forwards;
    }}
    @keyframes fadeUp {{ to {{ opacity:1; transform:translateY(0); }} }}

    /* DASHBOARD */
    .dashboard {{ padding: 1.5rem; max-width: 1200px; margin: 0 auto; }}
    .dash-label {{
      font-size: 0.65rem; font-weight: 700; letter-spacing: 0.15em; text-transform: uppercase;
      color: var(--gold); margin-bottom: 1rem;
    }}

    /* 3D CARDS */
    .cards-grid {{
      display: grid; gap: 1.25rem;
      grid-template-columns: repeat(auto-fill, minmax(280px, 1fr));
    }}
    .card-3d {{
      perspective: 800px; cursor: pointer;
      -webkit-tap-highlight-color: transparent;
    }}
    .card-inner {{
      background: var(--bg-card); border: 1px solid var(--glass-border);
      border-radius: 14px; padding: 1.5rem;
      transition: transform 0.4s cubic-bezier(0.23,1,0.32,1), box-shadow 0.4s, border-color 0.3s;
      transform-style: preserve-3d; position: relative; overflow: hidden;
      min-height: 160px; display: flex; flex-direction: column; justify-content: space-between;
    }}
    .card-inner::before {{
      content: ''; position: absolute; top: 0; left: 0; right: 0; height: 3px;
      background: linear-gradient(90deg, var(--gold), var(--teal)); opacity: 0;
      transition: opacity 0.3s;
    }}
    .card-3d:hover .card-inner {{
      transform: translateY(-6px) rotateX(2deg) rotateY(-1deg);
      box-shadow: 0 20px 50px rgba(0,0,0,0.4); border-color: rgba(197,148,58,0.25);
    }}
    .card-3d:hover .card-inner::before {{ opacity: 1; }}
    .card-num {{
      font-family: 'Amiri', serif; font-size: 2.5rem;
      color: rgba(197,148,58,0.1); position: absolute; top: 0.5rem; right: 1rem;
      line-height: 1;
    }}
    .card-title {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.25rem; font-weight: 600;
      margin-bottom: 0.5rem; line-height: 1.3; padding-right: 2rem;
    }}
    .h1-card .card-title {{ font-size: 1.35rem; }}
    .card-preview {{
      font-size: 0.85rem; color: var(--text-dim); line-height: 1.6;
      flex: 1; margin-bottom: 0.75rem;
      display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden;
    }}
    .card-meta {{
      font-size: 0.7rem; font-weight: 600; letter-spacing: 0.08em; text-transform: uppercase;
      color: var(--teal);
    }}

    /* VIEWS (H2 list, content) */
    .view {{ padding: 1.5rem; max-width: 1000px; margin: 0 auto; animation: viewIn 0.35s ease; }}
    @keyframes viewIn {{ from {{ opacity: 0; transform: translateY(15px); }} to {{ opacity: 1; transform: translateY(0); }} }}

    .back-btn {{
      display: inline-flex; align-items: center; gap: 0.3rem;
      background: var(--glass); border: 1px solid var(--glass-border); color: var(--text-dim);
      padding: 0.45rem 1rem; border-radius: 8px; font-size: 0.8rem; font-weight: 500;
      cursor: pointer; transition: all 0.2s; margin-bottom: 1.5rem;
      font-family: 'Inter', sans-serif; -webkit-tap-highlight-color: transparent;
    }}
    .back-btn:hover {{ color: var(--text); background: var(--bg-card); }}

    .view-header {{ text-align: center; margin-bottom: 2rem; }}
    .view-eyebrow {{
      font-size: 0.6rem; font-weight: 700; letter-spacing: 0.15em; text-transform: uppercase;
      color: var(--gold); margin-bottom: 0.4rem;
    }}
    .view-title {{
      font-family: 'Cormorant Garamond', serif; font-size: clamp(1.5rem,3.5vw,2.25rem);
      font-weight: 600; line-height: 1.25;
    }}
    .section-subtitle {{
      font-size: 0.95rem; color: var(--text-dim); margin-top: 0.5rem;
    }}

    .h1-body-content {{
      background: var(--bg-card); border: 1px solid var(--glass-border);
      border-radius: 12px; padding: 1.5rem; margin-bottom: 2rem;
    }}
    .h2-grid {{ margin-top: 1rem; }}

    /* CONTENT BODY */
    .content-body {{ max-width: 800px; margin: 0 auto; }}
    .lesson-h3 {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.2rem; font-weight: 600;
      margin: 2rem 0 0.75rem; color: var(--teal);
    }}
    .lesson-section-label {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.1rem; font-weight: 600;
      margin: 1.5rem 0 0.75rem; color: var(--blue);
      padding-left: 0.75rem; border-left: 3px solid var(--blue);
    }}
    .lesson-p {{
      font-size: 0.95rem; color: var(--text-dim); line-height: 1.75; margin-bottom: 0.9rem;
    }}
    .lesson-bullet {{
      display: flex; gap: 0.6rem; align-items: flex-start;
      margin-bottom: 0.6rem; font-size: 0.95rem; color: var(--text-dim); line-height: 1.7;
    }}
    .bullet-dot {{
      width: 5px; height: 5px; min-width: 5px; background: var(--gold);
      border-radius: 50%; margin-top: 0.5rem;
    }}
    .lesson-img {{
      margin: 1.25rem 0; border-radius: 10px; overflow: hidden;
      border: 1px solid var(--glass-border); background: var(--bg-card);
    }}
    .lesson-img img {{ width: 100%; height: auto; display: block; }}

    /* TABLE */
    .lesson-table-wrap {{
      margin: 1.25rem 0; border-radius: 10px; overflow: hidden;
      border: 1px solid var(--glass-border); overflow-x: auto; -webkit-overflow-scrolling: touch;
    }}
    .lesson-table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
    .lesson-table thead th {{
      background: rgba(197,148,58,0.15); color: var(--gold-light); font-weight: 600;
      font-size: 0.75rem; letter-spacing: 0.03em; text-align: left;
      padding: 0.6rem 0.85rem; border-bottom: 2px solid rgba(197,148,58,0.25); white-space: nowrap;
    }}
    .lesson-table tbody td {{
      padding: 0.55rem 0.85rem; border-bottom: 1px solid rgba(255,255,255,0.04);
      color: var(--text-dim); vertical-align: middle;
    }}
    .lesson-table tbody tr:hover {{ background: rgba(255,255,255,0.02); }}
    .lesson-table tbody td:first-child {{
      font-family: 'Noto Naskh Arabic','Amiri',serif; font-size: 1.4rem;
      color: var(--text); direction: rtl; text-align: center; width: 70px;
    }}
    .lesson-table tbody tr:last-child td {{ border-bottom: none; }}

    /* EXAMPLE & EXERCISE */
    .example-block {{
      background: var(--bg-card); border: 1px solid var(--glass-border);
      border-left: 3px solid var(--gold); border-radius: 10px;
      padding: 1rem 1.25rem; margin: 1rem 0;
    }}
    .example-line {{
      font-size: 1rem; line-height: 1.9; color: var(--text);
      padding: 0.3rem 0; border-bottom: 1px solid rgba(255,255,255,0.04);
    }}
    .example-line:last-child {{ border-bottom: none; }}
    .exercise-block {{
      background: rgba(167,139,250,0.05); border: 1px solid rgba(167,139,250,0.15);
      border-radius: 10px; padding: 1.25rem; margin: 1.25rem 0;
    }}
    .exercise-title {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.1rem; font-weight: 600;
      color: var(--purple); margin-bottom: 0.6rem;
    }}
    .exercise-item {{
      font-size: 0.9rem; color: var(--text-dim); line-height: 1.7;
      padding: 0.25rem 0 0.25rem 0.85rem; border-left: 2px solid rgba(167,139,250,0.2);
      margin-bottom: 0.35rem;
    }}

    /* SPEAKABLE */
    .speakable {{
      font-family: 'Noto Naskh Arabic','Amiri',serif; color: var(--gold-light);
      cursor: pointer; padding: 0.05em 0.1em; border-radius: 3px;
      transition: background 0.2s, color 0.2s; direction: rtl; unicode-bidi: isolate;
    }}
    .speakable:hover {{ background: rgba(197,148,58,0.15); color: #fff; }}
    .speakable.speaking {{ background: rgba(45,212,191,0.15); color: var(--teal); }}

    /* SPEAKING INDICATOR */
    .speaking-indicator {{
      position: fixed; bottom: 1.25rem; right: 1.25rem;
      background: rgba(197,148,58,0.9); color: var(--bg); padding: 0.4rem 0.9rem;
      border-radius: 100px; font-size: 0.7rem; font-weight: 600;
      display: flex; align-items: center; gap: 0.35rem;
      opacity: 0; transform: translateY(10px); transition: opacity 0.3s, transform 0.3s;
      z-index: 999; pointer-events: none;
    }}
    .speaking-indicator.show {{ opacity: 1; transform: translateY(0); }}
    .sound-bars {{ display: flex; gap: 2px; align-items: center; height: 10px; }}
    .sound-bar {{
      width: 2px; background: var(--bg); border-radius: 2px;
      animation: sbar 0.6s ease-in-out infinite alternate;
    }}
    .sound-bar:nth-child(1) {{ height: 3px; }} .sound-bar:nth-child(2) {{ height: 6px; animation-delay:.15s; }}
    .sound-bar:nth-child(3) {{ height: 9px; animation-delay:.3s; }} .sound-bar:nth-child(4) {{ height: 4px; animation-delay:.45s; }}
    @keyframes sbar {{ to {{ height: 10px; }} }}

    /* RESPONSIVE */
    @media (max-width: 768px) {{
      .cards-grid {{ grid-template-columns: 1fr; }}
      .dashboard, .view {{ padding: 1rem; }}
      .card-inner {{ min-height: 130px; padding: 1.25rem; }}
    }}
    @media (prefers-reduced-motion: reduce) {{
      *,*::before,*::after {{ animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }}
    }}
    @supports (padding: env(safe-area-inset-bottom)) {{
      .speaking-indicator {{ bottom: calc(1.25rem + env(safe-area-inset-bottom)); }}
    }}
  </style>
</head>
<body>

  <div class="speaking-indicator" id="speakInd">
    <div class="sound-bars"><div class="sound-bar"></div><div class="sound-bar"></div><div class="sound-bar"></div><div class="sound-bar"></div></div>
    Speaking...
  </div>

  <nav>
    <a class="nav-brand" onclick="showDashboard()"><span class="ar">نحو</span> Nahw</a>
    <div class="nav-breadcrumb" id="breadcrumb"></div>
  </nav>

  <!-- HERO -->
  <div class="hero" id="heroSection">
    <canvas id="heroCanvas"></canvas>
    <div class="hero-content">
      <div class="hero-calligraphy">عِلمُ النَّحو</div>
      <div class="hero-title">{html_mod.escape(title)}</div>
    </div>
  </div>

  <!-- DASHBOARD (H1 cards) -->
  <div class="dashboard" id="dashboardView">
    <div class="dash-label">Lessons</div>
    <div class="cards-grid">
      {dashboard_cards}
    </div>
  </div>

  <!-- H2 VIEWS -->
  {h2_divs}

  <!-- CONTENT VIEWS -->
  {content_divs}

  <script>
    const isMobile = /iPhone|iPad|iPod|Android/i.test(navigator.userAgent);
    const prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

    // Canvas
    if (!prefersReduced) {{
      const c = document.getElementById('heroCanvas'), ctx = c.getContext('2d');
      let w,h,ps=[];
      function rs() {{ w=c.width=c.offsetWidth; h=c.height=c.offsetHeight; }}
      rs(); window.addEventListener('resize',rs);
      for(let i=0;i<(isMobile?20:40);i++) ps.push({{x:Math.random()*w,y:Math.random()*h,vx:(Math.random()-.5)*.3,vy:(Math.random()-.5)*.3,r:Math.random()*1.5+.5,a:Math.random()*.25+.05}});
      (function d(){{ctx.clearRect(0,0,w,h);ps.forEach(p=>{{p.x+=p.vx;p.y+=p.vy;if(p.x<0)p.x=w;if(p.x>w)p.x=0;if(p.y<0)p.y=h;if(p.y>h)p.y=0;ctx.beginPath();ctx.arc(p.x,p.y,p.r,0,Math.PI*2);ctx.fillStyle=`rgba(197,148,58,${{p.a}})`;ctx.fill();}});requestAnimationFrame(d);}})();
    }}

    // Navigation
    const dashboard = document.getElementById('dashboardView');
    const heroSection = document.getElementById('heroSection');
    const breadcrumb = document.getElementById('breadcrumb');
    const h1Titles = {_json.dumps([c['title'] for c in h1_cards])};

    function hideAll() {{
      dashboard.style.display = 'none';
      document.querySelectorAll('.view').forEach(v => v.style.display = 'none');
    }}

    function showDashboard() {{
      hideAll();
      heroSection.style.display = '';
      dashboard.style.display = '';
      breadcrumb.innerHTML = '';
      window.scrollTo(0, 0);
      initSpeakables();
    }}

    function showH2(si) {{
      hideAll();
      heroSection.style.display = 'none';
      const view = document.getElementById('h2-view-' + si);
      if (view) view.style.display = '';
      breadcrumb.innerHTML = '<span onclick="showDashboard()">Home</span> / <span>' + h1Titles[si].substring(0,35) + '</span>';
      window.scrollTo(0, 0);
      initSpeakables();
    }}

    function showContent(si, hi) {{
      hideAll();
      heroSection.style.display = 'none';
      const view = document.getElementById('content-view-' + si + '-' + hi);
      if (view) view.style.display = '';
      breadcrumb.innerHTML = '<span onclick="showDashboard()">Home</span> / <span onclick="showH2(' + si + ')">' + h1Titles[si].substring(0,25) + '</span> / <span>Detail</span>';
      window.scrollTo(0, 0);
      initSpeakables();
    }}

    // Speech
    let sr=false, av=null;
    if('speechSynthesis' in window) {{
      const lv=()=>{{av=speechSynthesis.getVoices().find(v=>v.lang.startsWith('ar'))||null;sr=true;}};
      speechSynthesis.onvoiceschanged=lv; lv();
    }}
    function speak(t,el) {{
      if(!sr)return; speechSynthesis.cancel();
      const u=new SpeechSynthesisUtterance(t); u.lang='ar-SA'; if(av)u.voice=av; u.rate=0.8;
      const ind=document.getElementById('speakInd');
      ind.classList.add('show'); if(el)el.classList.add('speaking');
      u.onend=u.onerror=()=>{{ind.classList.remove('show');if(el)el.classList.remove('speaking');}};
      setTimeout(()=>ind.classList.remove('show'),3000);
      speechSynthesis.speak(u);
    }}

    function initSpeakables() {{
      document.querySelectorAll('.speakable:not([data-bound])').forEach(el => {{
        el.setAttribute('data-bound','1');
        let t;
        el.addEventListener('mouseenter',()=>{{t=setTimeout(()=>speak(el.dataset.ar,el),250);}});
        el.addEventListener('mouseleave',()=>clearTimeout(t));
        el.addEventListener('click',()=>speak(el.dataset.ar,el));
      }});
    }}

    // 3D tilt on cards
    document.querySelectorAll('.card-3d').forEach(card => {{
      const inner = card.querySelector('.card-inner');
      card.addEventListener('mousemove', e => {{
        const r = card.getBoundingClientRect();
        const x = (e.clientX - r.left) / r.width - 0.5;
        const y = (e.clientY - r.top) / r.height - 0.5;
        inner.style.transform = `translateY(-6px) rotateY(${{x*10}}deg) rotateX(${{-y*10}}deg)`;
      }});
      card.addEventListener('mouseleave', () => {{ inner.style.transform = ''; }});
    }});

    // Init
    showDashboard();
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
