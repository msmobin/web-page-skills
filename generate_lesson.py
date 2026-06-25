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

        if text.strip().lower() == 'question':
            classified.append({**item, 'type': 'question_label'})
            continue

        if text.strip().lower() == 'answer':
            classified.append({**item, 'type': 'answer_label'})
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

    answer_counter = [0]

    def render_blocks(blocks):
        """Render a list of content blocks to HTML."""
        bh = []
        in_example = False
        in_exercise = False
        in_answer = False

        def render_item(t, text, imgs):
            nonlocal in_example, in_exercise, in_answer
            out = []

            if in_example and t != 'example':
                out.append('</div>')
                in_example = False

            if t == 'h3':
                out.append(f'<h4 class="lesson-h3">{render_text(text)}</h4>')
            elif t == 'section_label':
                out.append(f'<h4 class="lesson-section-label">{render_text(text)}</h4>')
            elif t == 'exercise_heading':
                if in_answer:
                    out.append('</div></div>')
                    in_answer = False
                if in_exercise:
                    out.append('</div>')
                out.append(f'<div class="exercise-block">')
                out.append(f'<h4 class="exercise-title">{render_text(text)}</h4>')
                in_exercise = True
            elif t == 'question_label':
                if in_answer:
                    out.append('</div></div>')
                    in_answer = False
                out.append(f'<div class="qa-question-label">Question</div>')
            elif t == 'answer_label':
                aid = f'ans-{answer_counter[0]}'
                answer_counter[0] += 1
                out.append(f'<div class="qa-answer-wrap" id="{aid}">')
                out.append(f'<div class="qa-answer-label">Answer <span class="qa-hover-hint">(hover to reveal)</span></div>')
                out.append(f'<div class="qa-answer-content">')
                in_answer = True
            elif t == 'exercise_item':
                out.append(f'<div class="exercise-item">{render_text(text)}</div>')
            elif t == 'table':
                rows = item.get('rows', [])
                if rows:
                    out.append('<div class="lesson-table-wrap"><table class="lesson-table">')
                    for ri, row in enumerate(rows):
                        tag = 'th' if ri == 0 else 'td'
                        if ri == 0:
                            out.append('<thead><tr>')
                        elif ri == 1:
                            out.append('</thead><tbody><tr>')
                        else:
                            out.append('<tr>')
                        for cell in row:
                            rendered = render_text(cell) if cell else '&nbsp;'
                            out.append(f'<{tag}>{rendered}</{tag}>')
                        out.append('</tr>')
                    out.append('</tbody></table></div>')
            elif t == 'example':
                if not in_example:
                    out.append('<div class="example-block">')
                    in_example = True
                out.append(f'<div class="example-line">{render_text(text)}</div>')
            elif t == 'bullet':
                clean = re.sub(r'^[•\\-–]\\s*', '', text).strip()
                out.append(f'<div class="lesson-bullet"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')
            elif t == 'p' and text:
                if text.startswith('•') or text.startswith('-'):
                    clean = re.sub(r'^[•\\-–]\\s*', '', text).strip()
                    out.append(f'<div class="lesson-bullet"><span class="bullet-dot"></span><span>{render_text(clean)}</span></div>')
                else:
                    out.append(f'<p class="lesson-p">{render_text(text)}</p>')

            for img_src in imgs:
                out.append(f'<div class="lesson-img"><img src="{img_src}" alt="Lesson illustration" loading="lazy"/></div>')

            return ''.join(out)

        for item in blocks:
            t = item['type']
            text = item.get('text', '')
            imgs = item.get('images', [])
            bh.append(render_item(t, text, imgs))

        if in_example:
            bh.append('</div>')
        if in_answer:
            bh.append('</div></div>')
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
      <div style="text-align:center;margin-top:2rem;">
        <button class="back-btn" onclick="showDashboard()">&#8592; Back to Dashboard</button>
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
      <div style="text-align:center;margin-top:2rem;display:flex;gap:0.75rem;justify-content:center;flex-wrap:wrap;">
        <button class="back-btn" onclick="showH2({v["si"]})">&#8592; Back to {html_mod.escape(v["parent_title"][:30])}</button>
        <button class="back-btn" onclick="showDashboard()">&#8592; Back to Dashboard</button>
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
      --bg: #EDF2F7; --bg2: #E2EBF0; --bg-card: #FFFFFF;
      --glass: rgba(0,0,0,0.03); --glass-border: rgba(0,0,0,0.1);
      --gold: #1B6B3A; --gold-light: #248A4A; --teal: #1976A8;
      --blue: #2196C8; --purple: #6B5BAE; --rose: #C0435A;
      --text: #1A2B3C; --text-dim: #4A6378; --text-dimmer: #7A9AB0;
      --nav-bg: rgba(237,242,247,0.95); --table-head: rgba(27,107,58,0.15);
      --table-border: rgba(27,107,58,0.25); --card-shadow: rgba(0,0,0,0.12);
      --card-bg: linear-gradient(135deg, #3A9BD5, #1DBFB0);
      --card-text: #FFFFFF; --card-text-dim: rgba(255,255,255,0.85);
      --card-accent: rgba(255,255,255,0.7); --card-border: transparent;
      --card-num-color: rgba(255,255,255,0.2);
      --en-scale: 1; --ar-scale: 1;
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
      background: var(--nav-bg); backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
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
      background: linear-gradient(135deg, var(--gold-light), var(--gold));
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
      background: var(--card-bg); border: 1px solid var(--card-border);
      border-radius: 16px; padding: 1.5rem;
      transition: transform 0.4s cubic-bezier(0.23,1,0.32,1), box-shadow 0.4s;
      transform-style: preserve-3d; position: relative; overflow: hidden;
      min-height: 160px; display: flex; flex-direction: column; justify-content: space-between;
      box-shadow: 0 4px 15px var(--card-shadow);
    }}
    .card-3d:hover .card-inner {{
      transform: translateY(-8px) rotateX(3deg) rotateY(-2deg);
      box-shadow: 0 16px 40px rgba(0,0,0,0.18);
    }}
    .card-num {{
      font-family: 'Amiri', serif; font-size: 2.5rem;
      color: var(--card-num-color); position: absolute; top: 0.5rem; right: 1rem;
      line-height: 1;
    }}
    .card-title {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.25rem; font-weight: 600;
      margin-bottom: 0.5rem; line-height: 1.3; padding-right: 2rem;
      color: var(--card-text);
    }}
    .h1-card .card-title {{ font-size: 1.35rem; }}
    .card-preview {{
      font-size: 0.85rem; color: var(--card-text-dim); line-height: 1.6;
      flex: 1; margin-bottom: 0.75rem;
      display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden;
    }}
    .card-meta {{
      font-size: 0.7rem; font-weight: 600; letter-spacing: 0.08em; text-transform: uppercase;
      color: var(--card-accent);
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
      font-weight: 600; line-height: 1.25; color: var(--gold);
      padding-bottom: 0.6rem; border-bottom: 4px solid var(--gold);
      display: inline-block;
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
      margin: 2rem 0 0.75rem; color: var(--gold);
      padding-bottom: 0.4rem; border-bottom: 3px solid var(--gold);
    }}
    .lesson-section-label {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.1rem; font-weight: 600;
      margin: 1.5rem 0 0.75rem; color: var(--blue);
      padding-left: 0.75rem; border-left: 4px solid var(--blue);
    }}
    .lesson-p {{
      font-size: calc(0.95rem * var(--en-scale)); color: var(--text-dim); line-height: 1.75; margin-bottom: 0.9rem;
    }}
    .lesson-bullet {{
      display: flex; gap: 0.6rem; align-items: flex-start;
      margin-bottom: 0.6rem; font-size: calc(0.95rem * var(--en-scale)); color: var(--text-dim); line-height: 1.7;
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
    .lesson-table {{ width: 100%; border-collapse: collapse; font-size: calc(0.9rem * var(--en-scale)); }}
    .lesson-table thead th {{
      background: var(--table-head); color: var(--gold); font-weight: 600;
      font-size: 0.75rem; letter-spacing: 0.03em; text-align: left;
      padding: 0.6rem 0.85rem; border-bottom: 2px solid var(--table-border); white-space: nowrap;
    }}
    .lesson-table tbody td {{
      padding: 0.55rem 0.85rem; border-bottom: 1px solid var(--glass-border);
      color: var(--text-dim); vertical-align: middle;
    }}
    .lesson-table tbody tr:hover {{ background: var(--glass); }}
    .lesson-table tbody td:first-child {{
      font-family: 'Noto Naskh Arabic','Amiri',serif; font-size: calc(1.4rem * var(--ar-scale));
      color: var(--text); direction: rtl; text-align: center; width: 70px;
    }}
    .lesson-table tbody tr:last-child td {{ border-bottom: none; }}

    /* EXAMPLE & EXERCISE */
    .example-block {{
      background: var(--bg-card); border: 1px solid var(--glass-border);
      border-left: 4px solid var(--gold);
      border-radius: 10px; padding: 1rem 1.25rem 1rem 1.75rem; margin: 1rem 0;
    }}
    .example-line {{
      font-size: calc(1rem * var(--en-scale)); line-height: 1.9; color: var(--text);
      padding: 0.2rem 0; position: relative; padding-left: 1rem;
    }}
    .example-line::before {{
      content: '\\2022'; position: absolute; left: 0; color: var(--gold);
    }}
    .exercise-block {{
      background: rgba(167,139,250,0.05); border: 1px solid rgba(167,139,250,0.2);
      border-left: 4px solid var(--purple);
      border-radius: 10px; padding: 1.25rem; margin: 1.25rem 0;
    }}
    .exercise-title {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.1rem; font-weight: 600;
      color: var(--purple); margin-bottom: 0.6rem;
    }}
    /* Q&A */
    .qa-question-label {{
      font-size: 0.85rem; font-weight: 600; color: var(--gold);
      text-transform: uppercase; letter-spacing: 0.08em;
      margin: 1rem 0 0.5rem; padding: 0.3rem 0.6rem;
      background: var(--table-head); border-radius: 6px; display: inline-block;
    }}
    .qa-answer-wrap {{
      margin: 1rem 0 1.25rem; position: relative;
    }}
    .qa-answer-label {{
      font-size: 0.85rem; font-weight: 600; color: var(--purple);
      text-transform: uppercase; letter-spacing: 0.08em;
      margin-bottom: 0.4rem; padding: 0.3rem 0.6rem;
      background: rgba(107,91,174,0.1); border-radius: 6px; display: inline-block;
      cursor: pointer;
    }}
    .qa-hover-hint {{
      font-weight: 400; font-size: 0.7rem; text-transform: none; letter-spacing: 0;
      color: var(--text-dimmer); font-style: italic;
    }}
    .qa-answer-content {{
      background: var(--bg-card); border: 2px dashed var(--purple);
      border-radius: 10px; padding: 1rem 1.25rem; position: relative;
      filter: blur(5px); opacity: 0.4; transition: filter 0.3s, opacity 0.3s;
      user-select: none; -webkit-user-select: none;
    }}
    .qa-answer-wrap:hover .qa-answer-content,
    .qa-answer-wrap.revealed .qa-answer-content {{
      filter: blur(0); opacity: 1; user-select: auto; -webkit-user-select: auto;
    }}
    .qa-answer-wrap:hover .qa-hover-hint {{ display: none; }}
    .qa-answer-wrap:hover .qa-answer-label::after {{
      content: ' (visible)'; font-weight: 400; font-size: 0.7rem;
      text-transform: none; letter-spacing: 0; color: var(--teal); font-style: italic;
    }}

    .exercise-item {{
      font-size: calc(0.9rem * var(--en-scale)); color: var(--text-dim); line-height: 1.7;
      padding: 0.25rem 0 0.25rem 0.85rem; border-left: 2px solid rgba(167,139,250,0.2);
      margin-bottom: 0.35rem;
    }}

    /* SPEAKABLE */
    .speakable {{
      font-family: 'Noto Naskh Arabic','Amiri',serif; color: var(--gold-light);
      cursor: pointer; padding: 0.05em 0.1em; border-radius: 3px;
      transition: background 0.2s, color 0.2s; direction: rtl; unicode-bidi: isolate;
      font-size: calc(1em * var(--ar-scale));
    }}
    .speakable:hover {{ background: rgba(197,148,58,0.15); color: #fff; }}
    .speakable.speaking {{ background: rgba(45,212,191,0.15); color: var(--teal); }}
    .card-inner .speakable {{ color: #FFFFFF; text-decoration: underline; text-decoration-color: rgba(255,255,255,0.4); text-underline-offset: 3px; }}
    .card-inner .speakable:hover {{ background: rgba(255,255,255,0.15); color: #FFFFFF; }}

    /* SPEAKING INDICATOR */
    .speaking-indicator {{
      position: fixed; bottom: 1.25rem; right: 1.25rem;
      background: var(--gold); color: #fff; padding: 0.4rem 0.9rem;
      border-radius: 100px; font-size: 0.7rem; font-weight: 600;
      display: flex; align-items: center; gap: 0.35rem;
      opacity: 0; transform: translateY(10px); transition: opacity 0.3s, transform 0.3s;
      z-index: 999; pointer-events: none;
    }}
    .speaking-indicator.show {{ opacity: 1; transform: translateY(0); }}
    .sound-bars {{ display: flex; gap: 2px; align-items: center; height: 10px; }}
    .sound-bar {{
      width: 2px; background: #fff; border-radius: 2px;
      animation: sbar 0.6s ease-in-out infinite alternate;
    }}
    .sound-bar:nth-child(1) {{ height: 3px; }} .sound-bar:nth-child(2) {{ height: 6px; animation-delay:.15s; }}
    .sound-bar:nth-child(3) {{ height: 9px; animation-delay:.3s; }} .sound-bar:nth-child(4) {{ height: 4px; animation-delay:.45s; }}
    @keyframes sbar {{ to {{ height: 10px; }} }}

    /* THEME SWITCHER */
    .theme-btn {{
      background: var(--glass); border: 1px solid var(--glass-border); color: var(--text-dim);
      width: 34px; height: 34px; border-radius: 50%; cursor: pointer;
      display: flex; align-items: center; justify-content: center; font-size: 16px;
      transition: all 0.2s; -webkit-tap-highlight-color: transparent;
    }}
    .theme-btn:hover {{ background: var(--bg2); color: var(--text); }}
    .theme-overlay {{
      position: fixed; inset: 0; background: rgba(0,0,0,0.3); z-index: 200;
      display: none; align-items: flex-start; justify-content: center; padding-top: 60px;
      backdrop-filter: blur(4px); -webkit-backdrop-filter: blur(4px);
    }}
    .theme-overlay.open {{ display: flex; }}
    .theme-panel {{
      background: var(--bg-card); border: 1px solid var(--glass-border);
      border-radius: 16px; padding: 1.5rem; width: 90%; max-width: 600px;
      max-height: 80vh; overflow-y: auto; box-shadow: 0 20px 60px rgba(0,0,0,0.15);
    }}
    .theme-panel-title {{
      font-family: 'Cormorant Garamond', serif; font-size: 1.25rem; font-weight: 600;
      color: var(--text); margin-bottom: 0.25rem;
    }}
    .theme-panel-desc {{
      font-size: 0.8rem; color: var(--text-dim); margin-bottom: 1rem;
    }}
    .theme-grid {{
      display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 10px;
    }}
    .theme-option {{
      border: 2px solid transparent; border-radius: 10px; padding: 12px;
      cursor: pointer; transition: all 0.2s; position: relative;
    }}
    .theme-option:hover {{ border-color: var(--glass-border); }}
    .theme-option.active {{ border-color: var(--gold); }}
    .theme-option .swatches {{
      display: flex; gap: 4px; margin-bottom: 8px;
    }}
    .theme-option .swatch {{
      width: 22px; height: 22px; border-radius: 50%; border: 2px solid rgba(255,255,255,0.5);
    }}
    .theme-option .tname {{
      font-size: 0.8rem; font-weight: 500; color: var(--text);
    }}
    .theme-option .tdesc {{
      font-size: 0.65rem; color: var(--text-dim); margin-top: 2px;
    }}
    .theme-close {{
      position: absolute; top: 1rem; right: 1rem; background: none; border: none;
      color: var(--text-dim); font-size: 1.25rem; cursor: pointer;
    }}
    .font-step-btn {{
      background: var(--glass); border: 1px solid var(--glass-border); color: var(--text);
      width: 32px; height: 32px; border-radius: 8px; cursor: pointer;
      font-size: 0.85rem; font-weight: 600; display: flex; align-items: center; justify-content: center;
      transition: background 0.2s; -webkit-tap-highlight-color: transparent;
      font-family: 'Inter', sans-serif;
    }}
    .font-step-btn:hover {{ background: var(--bg2); }}
    .font-reset-btn {{
      background: var(--glass); border: 1px solid var(--glass-border); color: var(--text-dim);
      padding: 0.4rem 1rem; border-radius: 8px; font-size: 0.8rem; cursor: pointer;
      width: 100%; transition: background 0.2s; font-family: 'Inter', sans-serif;
    }}
    .font-reset-btn:hover {{ background: var(--bg2); color: var(--text); }}

    /* RESPONSIVE */
    @media (max-width: 768px) {{
      .cards-grid {{ grid-template-columns: 1fr; }}
      .dashboard, .view {{ padding: 1rem; }}
      .card-inner {{ min-height: 130px; padding: 1.25rem; }}
      .theme-grid {{ grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); }}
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
    <div style="display:flex;align-items:center;gap:12px;">
      <div class="nav-breadcrumb" id="breadcrumb"></div>
      <button class="theme-btn" onclick="toggleFontPanel()" title="Font size">&#65;&#8340;</button>
      <button class="theme-btn" onclick="toggleThemePanel()" title="Change theme">&#9998;</button>
    </div>
  </nav>

  <!-- FONT SIZE PANEL -->
  <div class="theme-overlay" id="fontOverlay" onclick="if(event.target===this)toggleFontPanel()">
    <div class="theme-panel" style="position:relative; max-width:400px;">
      <button class="theme-close" onclick="toggleFontPanel()">&times;</button>
      <div class="theme-panel-title">Font size</div>
      <div class="theme-panel-desc">Adjust English and Arabic text sizes independently.</div>
      <div style="margin-bottom:1.25rem;">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.4rem;">
          <label style="font-size:0.85rem;font-weight:500;color:var(--text);">English text</label>
          <span id="enSizeLabel" style="font-size:0.8rem;color:var(--text-dim);min-width:40px;text-align:right;">100%</span>
        </div>
        <div style="display:flex;align-items:center;gap:0.5rem;">
          <button class="font-step-btn" onclick="adjustFont('en',-0.1)">A&#8315;</button>
          <input type="range" id="enSlider" min="0.7" max="1.6" step="0.05" value="1" style="flex:1;accent-color:var(--gold);" oninput="setFont('en',this.value)">
          <button class="font-step-btn" onclick="adjustFont('en',0.1)">A&#8314;</button>
        </div>
        <div style="margin-top:0.5rem;font-size:calc(0.9rem * var(--en-scale));color:var(--text-dim);line-height:1.6;">
          Preview: Arabic grammar is the study of how words combine.
        </div>
      </div>
      <div style="margin-bottom:1rem;">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.4rem;">
          <label style="font-size:0.85rem;font-weight:500;color:var(--text);">Arabic text</label>
          <span id="arSizeLabel" style="font-size:0.8rem;color:var(--text-dim);min-width:40px;text-align:right;">100%</span>
        </div>
        <div style="display:flex;align-items:center;gap:0.5rem;">
          <button class="font-step-btn" onclick="adjustFont('ar',-0.1)">&#1575;&#8315;</button>
          <input type="range" id="arSlider" min="0.7" max="1.8" step="0.05" value="1" style="flex:1;accent-color:var(--gold);" oninput="setFont('ar',this.value)">
          <button class="font-step-btn" onclick="adjustFont('ar',0.1)">&#1575;&#8314;</button>
        </div>
        <div style="margin-top:0.5rem;direction:rtl;text-align:right;line-height:1.8;">
          <span class="speakable" data-ar="بِسْمِ اللَّهِ الرَّحْمَنِ الرَّحِيمِ" tabindex="0">بِسْمِ اللَّهِ الرَّحْمَنِ الرَّحِيمِ</span>
        </div>
      </div>
      <button class="font-reset-btn" onclick="resetFonts()">Reset to default</button>
    </div>
  </div>

  <!-- THEME PANEL -->
  <div class="theme-overlay" id="themeOverlay" onclick="if(event.target===this)toggleThemePanel()">
    <div class="theme-panel" style="position:relative;">
      <button class="theme-close" onclick="toggleThemePanel()">&times;</button>
      <div class="theme-panel-title">Choose a theme</div>
      <div class="theme-panel-desc">Pick a color scheme that suits your reading preference. Your choice is saved.</div>
      <div class="theme-grid" id="themeGrid"></div>
    </div>
  </div>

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

    // THEMES — each has page colors + card-specific overrides
    // cardBg can be a gradient string; cardText/cardTextDim/cardAccent/cardNumColor override card text
    const F = {{ cardBg:'#FFFFFF', cardText:'', cardTextDim:'', cardAccent:'', cardNumColor:'rgba(0,0,0,0.06)', cardBorder:'rgba(0,0,0,0.08)' }};
    const G = {{ cardBg:'linear-gradient(135deg, #3A9BD5, #1DBFB0)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent' }};
    const D = {{ cardBg:'rgba(255,255,255,0.04)', cardText:'', cardTextDim:'', cardAccent:'', cardNumColor:'rgba(255,255,255,0.06)', cardBorder:'rgba(255,255,255,0.1)' }};
    const THEMES = [
      {{ name:'Aqua gradient', desc:'3D gradient cards + green body', ...G, bg:'#EDF2F7', bg2:'#E2EBF0', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(0,0,0,0.1)', gold:'#14713B', goldLight:'#1A8F4C', teal:'#155E8A', blue:'#1A7AB8', purple:'#5B4BA0', rose:'#B03050', text:'#1A2B3C', textDim:'#4A6378', textDimmer:'#7A9AB0', navBg:'rgba(237,242,247,0.95)', tableHead:'rgba(10,80,35,0.25)', tableBorder:'rgba(10,80,35,0.55)', cardShadow:'rgba(0,0,0,0.12)' }},
      {{ name:'Ocean breeze', desc:'Blue-gray + teal', ...F, bg:'#F0F7FA', bg2:'#E4F0F5', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(0,0,0,0.1)', gold:'#0F6E56', goldLight:'#1D9E75', teal:'#185FA5', blue:'#378ADD', purple:'#6B5BAE', rose:'#C0435A', text:'#1A2B3C', textDim:'#4A6378', textDimmer:'#7A9AB0', navBg:'rgba(240,247,250,0.95)', tableHead:'rgba(15,110,86,0.12)', tableBorder:'rgba(15,110,86,0.2)', cardShadow:'rgba(0,0,0,0.06)' }},
      {{ name:'Emerald garden', desc:'Warm white + green', ...F, bg:'#F5F9F2', bg2:'#EAF3DE', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(59,109,17,0.15)', gold:'#3B6D11', goldLight:'#639922', teal:'#0F6E56', blue:'#378ADD', purple:'#6B5BAE', rose:'#C0435A', text:'#1C2E12', textDim:'#4A6340', textDimmer:'#7A9B6E', navBg:'rgba(245,249,242,0.95)', tableHead:'rgba(59,109,17,0.1)', tableBorder:'rgba(59,109,17,0.2)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Sky scholar', desc:'White + blue headers', ...F, bg:'#F8FAFC', bg2:'#E6F1FB', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(24,95,165,0.12)', gold:'#185FA5', goldLight:'#378ADD', teal:'#1D9E75', blue:'#185FA5', purple:'#6B5BAE', rose:'#C0435A', text:'#0C2340', textDim:'#3D5A7C', textDimmer:'#6B8FAF', navBg:'rgba(248,250,252,0.95)', tableHead:'rgba(24,95,165,0.1)', tableBorder:'rgba(24,95,165,0.2)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Mint frost', desc:'Mint + sea blue', ...F, bg:'#F0FAF6', bg2:'#E1F5EE', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(8,80,65,0.12)', gold:'#085041', goldLight:'#0F6E56', teal:'#0C447C', blue:'#185FA5', purple:'#6B5BAE', rose:'#C0435A', text:'#0A2E24', textDim:'#2D6B58', textDimmer:'#5A9E88', navBg:'rgba(240,250,246,0.95)', tableHead:'rgba(8,80,65,0.1)', tableBorder:'rgba(8,80,65,0.15)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Forest & lake', desc:'Cream + deep green', ...F, bg:'#FAFAF5', bg2:'#F0F0E8', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(0,0,0,0.08)', gold:'#27500A', goldLight:'#3B6D11', teal:'#0C447C', blue:'#185FA5', purple:'#6B5BAE', rose:'#C0435A', text:'#1A1C16', textDim:'#4A4D40', textDimmer:'#7A7D70', navBg:'rgba(250,250,245,0.95)', tableHead:'rgba(39,80,10,0.08)', tableBorder:'rgba(39,80,10,0.15)', cardShadow:'rgba(0,0,0,0.04)' }},
      {{ name:'Sapphire leaf', desc:'White + vivid blue', ...F, bg:'#FFFFFF', bg2:'#F0F7FA', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.02)', glassBorder:'rgba(0,0,0,0.08)', gold:'#042C53', goldLight:'#185FA5', teal:'#3B6D11', blue:'#378ADD', purple:'#6B5BAE', rose:'#C0435A', text:'#0C1B2A', textDim:'#3A5672', textDimmer:'#6888A5', navBg:'rgba(255,255,255,0.95)', tableHead:'rgba(4,44,83,0.08)', tableBorder:'rgba(4,44,83,0.15)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Rose quartz', desc:'Soft pink + teal', ...F, bg:'#FDF5F5', bg2:'#FAE8E8', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(192,67,90,0.12)', gold:'#993556', goldLight:'#C0435A', teal:'#0F6E56', blue:'#378ADD', purple:'#6B5BAE', rose:'#C0435A', text:'#2E1118', textDim:'#6B3D4A', textDimmer:'#9B6B7A', navBg:'rgba(253,245,245,0.95)', tableHead:'rgba(153,53,86,0.08)', tableBorder:'rgba(153,53,86,0.15)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Warm sand', desc:'Beige + terracotta', ...F, bg:'#FAF6F0', bg2:'#F0E8DA', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(0,0,0,0.08)', gold:'#993C1D', goldLight:'#D85A30', teal:'#0F6E56', blue:'#378ADD', purple:'#6B5BAE', rose:'#993C1D', text:'#2A1F14', textDim:'#6B5A48', textDimmer:'#9B8A78', navBg:'rgba(250,246,240,0.95)', tableHead:'rgba(153,60,29,0.08)', tableBorder:'rgba(153,60,29,0.15)', cardShadow:'rgba(0,0,0,0.05)' }},
      {{ name:'Royal gold', desc:'Cream + rich gold', cardBg:'linear-gradient(135deg, #B8860B, #DAA520, #C5943A)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#FDF8F0', bg2:'#F5EDDD', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(178,142,72,0.15)', gold:'#8B6914', goldLight:'#B8860B', teal:'#6B4C0A', blue:'#8B6914', purple:'#6B5BAE', rose:'#993C1D', text:'#3A2E1A', textDim:'#6B5A3C', textDimmer:'#9B8A6C', navBg:'rgba(253,248,240,0.95)', tableHead:'rgba(139,105,20,0.12)', tableBorder:'rgba(139,105,20,0.2)', cardShadow:'rgba(139,105,20,0.15)' }},
      {{ name:'Silver elegance', desc:'Cool gray + silver', cardBg:'linear-gradient(135deg, #708090, #A9B4C0, #8896A4)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#F4F5F7', bg2:'#E8EAEE', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(0,0,0,0.08)', gold:'#4A5568', goldLight:'#718096', teal:'#2D3748', blue:'#4A5568', purple:'#6B5BAE', rose:'#C0435A', text:'#1A202C', textDim:'#4A5568', textDimmer:'#A0AEC0', navBg:'rgba(244,245,247,0.95)', tableHead:'rgba(74,85,104,0.1)', tableBorder:'rgba(74,85,104,0.15)', cardShadow:'rgba(0,0,0,0.08)' }},
      {{ name:'Gold & emerald', desc:'Golden cards + green body', cardBg:'linear-gradient(135deg, #B8860B, #2E8B57)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#F5F9F2', bg2:'#EAF3DE', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(46,139,87,0.12)', gold:'#2E6B34', goldLight:'#3A8B44', teal:'#8B6914', blue:'#2E8B57', purple:'#6B5BAE', rose:'#C0435A', text:'#1C2E1A', textDim:'#3D6340', textDimmer:'#6B9B6E', navBg:'rgba(245,249,242,0.95)', tableHead:'rgba(46,107,52,0.1)', tableBorder:'rgba(46,107,52,0.2)', cardShadow:'rgba(0,0,0,0.1)' }},
      {{ name:'Platinum', desc:'Pure white + silver accents', ...F, cardBorder:'rgba(0,0,0,0.06)', bg:'#FAFAFA', bg2:'#F0F0F0', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.02)', glassBorder:'rgba(0,0,0,0.06)', gold:'#6B7280', goldLight:'#9CA3AF', teal:'#4B5563', blue:'#6B7280', purple:'#6B5BAE', rose:'#C0435A', text:'#111827', textDim:'#4B5563', textDimmer:'#9CA3AF', navBg:'rgba(250,250,250,0.95)', tableHead:'rgba(107,114,128,0.08)', tableBorder:'rgba(107,114,128,0.12)', cardShadow:'rgba(0,0,0,0.04)' }},
      {{ name:'Bronze sunset', desc:'Warm bronze gradient', cardBg:'linear-gradient(135deg, #8B5E3C, #CD853F, #A0764A)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#FAF5EE', bg2:'#F0E6D6', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(139,94,60,0.12)', gold:'#7B4F2A', goldLight:'#A0764A', teal:'#5C3D1E', blue:'#8B5E3C', purple:'#6B5BAE', rose:'#993C1D', text:'#2E1E0E', textDim:'#6B4E38', textDimmer:'#9B7E68', navBg:'rgba(250,245,238,0.95)', tableHead:'rgba(123,79,42,0.1)', tableBorder:'rgba(123,79,42,0.15)', cardShadow:'rgba(123,79,42,0.1)' }},
      {{ name:'Lavender dream', desc:'Soft purple + violet', cardBg:'linear-gradient(135deg, #7C3AED, #A78BFA, #8B5CF6)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#F5F3FF', bg2:'#EDE9FE', bgCard:'#FFFFFF', glass:'rgba(0,0,0,0.03)', glassBorder:'rgba(124,58,237,0.1)', gold:'#6D28D9', goldLight:'#7C3AED', teal:'#4C1D95', blue:'#6D28D9', purple:'#7C3AED', rose:'#C0435A', text:'#1E1B4B', textDim:'#4C3D8F', textDimmer:'#8B7EC0', navBg:'rgba(245,243,255,0.95)', tableHead:'rgba(109,40,217,0.08)', tableBorder:'rgba(109,40,217,0.15)', cardShadow:'rgba(109,40,217,0.08)' }},
      {{ name:'Midnight gold', desc:'Dark + gold accents', ...D, cardBg:'linear-gradient(135deg, #B8860B, #DAA520)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#0F0F0F', bg2:'#1A1A1A', bgCard:'rgba(255,255,255,0.04)', glass:'rgba(255,255,255,0.06)', glassBorder:'rgba(255,255,255,0.08)', gold:'#DAA520', goldLight:'#F0D060', teal:'#B8860B', blue:'#DAA520', purple:'#A78BFA', rose:'#FB7185', text:'#F0E8D8', textDim:'rgba(255,255,255,0.55)', textDimmer:'rgba(255,255,255,0.3)', navBg:'rgba(15,15,15,0.95)', tableHead:'rgba(218,165,32,0.12)', tableBorder:'rgba(218,165,32,0.2)', cardShadow:'rgba(0,0,0,0.4)' }},
      {{ name:'Midnight silver', desc:'Dark + silver accents', ...D, cardBg:'linear-gradient(135deg, #6B7B8D, #A0B0C0)', cardText:'#FFFFFF', cardTextDim:'rgba(255,255,255,0.85)', cardAccent:'rgba(255,255,255,0.7)', cardNumColor:'rgba(255,255,255,0.2)', cardBorder:'transparent', bg:'#111318', bg2:'#1A1D24', bgCard:'rgba(255,255,255,0.04)', glass:'rgba(255,255,255,0.06)', glassBorder:'rgba(255,255,255,0.08)', gold:'#A0B0C0', goldLight:'#C0CDD8', teal:'#8896A8', blue:'#A0B0C0', purple:'#A78BFA', rose:'#FB7185', text:'#E0E4EA', textDim:'rgba(255,255,255,0.5)', textDimmer:'rgba(255,255,255,0.3)', navBg:'rgba(17,19,24,0.95)', tableHead:'rgba(160,176,192,0.1)', tableBorder:'rgba(160,176,192,0.15)', cardShadow:'rgba(0,0,0,0.4)' }},
      {{ name:'Midnight', desc:'Classic dark', ...D, cardBg:'rgba(255,255,255,0.04)', bg:'#0B0B1A', bg2:'#10102A', bgCard:'rgba(255,255,255,0.04)', glass:'rgba(255,255,255,0.06)', glassBorder:'rgba(255,255,255,0.1)', gold:'#C5943A', goldLight:'#E8C880', teal:'#2DD4BF', blue:'#60A5FA', purple:'#A78BFA', rose:'#FB7185', text:'#E8E8F0', textDim:'rgba(255,255,255,0.5)', textDimmer:'rgba(255,255,255,0.3)', navBg:'rgba(11,11,26,0.9)', tableHead:'rgba(197,148,58,0.15)', tableBorder:'rgba(197,148,58,0.25)', cardShadow:'rgba(0,0,0,0.3)' }},
      {{ name:'Deep ocean', desc:'Navy + teal', ...D, cardBg:'rgba(255,255,255,0.05)', bg:'#0D1B2A', bg2:'#1B2838', bgCard:'rgba(255,255,255,0.05)', glass:'rgba(255,255,255,0.06)', glassBorder:'rgba(255,255,255,0.1)', gold:'#E8C880', goldLight:'#F0D898', teal:'#2DD4BF', blue:'#60A5FA', purple:'#A78BFA', rose:'#FB7185', text:'#D8E4F0', textDim:'rgba(255,255,255,0.5)', textDimmer:'rgba(255,255,255,0.3)', navBg:'rgba(13,27,42,0.9)', tableHead:'rgba(232,200,128,0.12)', tableBorder:'rgba(232,200,128,0.2)', cardShadow:'rgba(0,0,0,0.3)' }},
    ];

    function applyTheme(idx) {{
      const t = THEMES[idx];
      const r = document.documentElement.style;
      r.setProperty('--bg', t.bg); r.setProperty('--bg2', t.bg2);
      r.setProperty('--bg-card', t.bgCard); r.setProperty('--glass', t.glass);
      r.setProperty('--glass-border', t.glassBorder);
      r.setProperty('--gold', t.gold); r.setProperty('--gold-light', t.goldLight);
      r.setProperty('--teal', t.teal); r.setProperty('--blue', t.blue);
      r.setProperty('--purple', t.purple); r.setProperty('--rose', t.rose);
      r.setProperty('--text', t.text); r.setProperty('--text-dim', t.textDim);
      r.setProperty('--text-dimmer', t.textDimmer); r.setProperty('--nav-bg', t.navBg);
      r.setProperty('--table-head', t.tableHead); r.setProperty('--table-border', t.tableBorder);
      r.setProperty('--card-shadow', t.cardShadow);
      r.setProperty('--card-bg', t.cardBg);
      r.setProperty('--card-text', t.cardText || t.text);
      r.setProperty('--card-text-dim', t.cardTextDim || t.textDim);
      r.setProperty('--card-accent', t.cardAccent || t.teal);
      r.setProperty('--card-num-color', t.cardNumColor);
      r.setProperty('--card-border', t.cardBorder);
      document.querySelectorAll('.theme-option').forEach((el,i) => el.classList.toggle('active', i===idx));
      try {{ localStorage.setItem('nahw-theme', idx); }} catch(e) {{}}
    }}

    function toggleThemePanel() {{
      document.getElementById('themeOverlay').classList.toggle('open');
    }}

    // Build theme grid
    (function() {{
      const grid = document.getElementById('themeGrid');
      THEMES.forEach((t,i) => {{
        const el = document.createElement('div');
        el.className = 'theme-option';
        el.innerHTML = '<div class="swatches">'
          + '<div class="swatch" style="background:'+t.gold+';border-color:'+t.bg+'"></div>'
          + '<div class="swatch" style="background:'+t.teal+';border-color:'+t.bg+'"></div>'
          + '<div class="swatch" style="background:'+t.bg2+';border:1px solid '+t.glassBorder+'"></div>'
          + '</div><div class="tname">'+t.name+'</div><div class="tdesc">'+t.desc+'</div>';
        el.onclick = () => applyTheme(i);
        grid.appendChild(el);
      }});
      let saved = 0;
      try {{
        const ver = localStorage.getItem('nahw-theme-ver');
        if (ver === 'v3') {{
          saved = parseInt(localStorage.getItem('nahw-theme')) || 0;
          if (saved >= THEMES.length) saved = 0;
        }} else {{
          localStorage.setItem('nahw-theme-ver', 'v3');
          localStorage.setItem('nahw-theme', '0');
        }}
      }} catch(e) {{}}
      applyTheme(saved);
    }})();

    // Q&A REVEAL (touch support)
    document.addEventListener('click', function(e) {{
      const wrap = e.target.closest('.qa-answer-wrap');
      if (wrap) {{
        wrap.classList.toggle('revealed');
      }} else {{
        document.querySelectorAll('.qa-answer-wrap.revealed').forEach(el => el.classList.remove('revealed'));
      }}
    }});

    // FONT SIZE
    function toggleFontPanel() {{
      document.getElementById('fontOverlay').classList.toggle('open');
    }}
    function setFont(type, val) {{
      val = Math.round(parseFloat(val) * 100) / 100;
      document.documentElement.style.setProperty(type === 'en' ? '--en-scale' : '--ar-scale', val);
      document.getElementById(type + 'Slider').value = val;
      document.getElementById(type + 'SizeLabel').textContent = Math.round(val * 100) + '%';
      try {{ localStorage.setItem('nahw-font-' + type, val); }} catch(e) {{}}
    }}
    function adjustFont(type, delta) {{
      const slider = document.getElementById(type + 'Slider');
      let val = parseFloat(slider.value) + delta;
      val = Math.max(parseFloat(slider.min), Math.min(parseFloat(slider.max), val));
      setFont(type, val);
    }}
    function resetFonts() {{
      setFont('en', 1); setFont('ar', 1);
    }}
    (function() {{
      try {{
        const en = parseFloat(localStorage.getItem('nahw-font-en'));
        const ar = parseFloat(localStorage.getItem('nahw-font-ar'));
        if (en && en > 0) setFont('en', en);
        if (ar && ar > 0) setFont('ar', ar);
      }} catch(e) {{}}
    }})();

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
