import tkinter as tk
from tkinter import ttk, filedialog, colorchooser, messagebox, scrolledtext
import zipfile
import xml.etree.ElementTree as ET
import re
import os
import posixpath
import tempfile
import shutil
import logging
import atexit
import hashlib
import colorsys
import platform
import subprocess
import socket
import getpass
from datetime import datetime, timezone
from docx import Document
from lxml import etree as LET

try:
    import win32com.client
except ImportError:
    win32com = None

APP_NAME = 'Word rsidR Colorizer'
APP_VERSION = '1.8'

# ---------------------------------------------------------------------------
# Logger
# ---------------------------------------------------------------------------
logging.basicConfig(level=logging.DEBUG,
                    format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Colour palette  (Microsoft Word–inspired)
# ---------------------------------------------------------------------------
C = {
    'ribbon_bg':         '#2B579A',
    'ribbon_btn_hover':  '#1E4480',
    'ribbon_btn_press':  '#16336B',
    'ribbon_fg':         '#FFFFFF',
    'sidebar_bg':        '#EFF3F8',
    'sidebar_border':    '#C7D3E8',
    'sidebar_header_bg': '#2B579A',
    'sidebar_header_fg': '#FFFFFF',
    'row_bg':            '#FFFFFF',
    'row_bg_alt':        '#F5F8FD',
    'row_hover':         '#DCE8F8',
    'row_border':        '#D6E0EF',
    'row_fg':            '#1A1A1A',
    'swatch_empty':      '#E0E0E0',
    'reset_fg':          '#2B579A',
    'preview_bg':        '#F1F1F1',
    'page_bg':           '#FFFFFF',
    'page_shadow':       '#CCCCCC',
    'status_bg':         '#2B579A',
    'status_fg':         '#FFFFFF',
    'app_bg':            '#F3F3F3',
    'divider':           '#C7D3E8',
    'text_muted':        '#5A6A80',
}

# ---------------------------------------------------------------------------
# Story parts: body, headers, footers, footnotes, endnotes and comments
# ---------------------------------------------------------------------------
# Version 1.6 reads and writes every part of the package that holds visible
# text, using structured XML (lxml, installed with python-docx). Earlier
# versions edited word/document.xml only, with regular expressions.
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'


def _w(tag):
    return f'{{{W_NS}}}{tag}'


MC_FALLBACK = f'{{{MC_NS}}}Fallback'

# Relationship types (last segment of the Type URI) of the parts that hold
# visible text, and the order in which they are shown in preview and report.
STORY_KINDS = ('header', 'footer', 'footnotes', 'endnotes', 'comments')
KIND_ORDER = {'body': 0, 'header': 1, 'footer': 2,
              'footnotes': 3, 'endnotes': 4, 'comments': 5}
KIND_HEADINGS = {'body': 'Body', 'footnotes': 'Footnotes',
                 'endnotes': 'Endnotes', 'comments': 'Comments'}

# Child elements of w:rPr in the order the schema requires (CT_RPr). w:color
# must follow the elements listed before it, or Word may reject the file.
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
             'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
             'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
             'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
             'eastAsianLayout', 'specVanish', 'oMath']
_RPR_BEFORE_COLOR = {_w(t) for t in RPR_ORDER[:RPR_ORDER.index('color')]}

_SEQ_RE = re.compile(r'\bSEQ\s+([^\s\\]+)', re.IGNORECASE)


def _parse_xml(data):
    """Parse XML bytes from the package without resolving entities or
    touching the network (the document is untrusted evidence)."""
    parser = LET.XMLParser(resolve_entities=False, no_network=True)
    return LET.fromstring(data, parser)


def _serialize_xml(root):
    return LET.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _natural_key(name):
    return [int(t) if t.isdigit() else t for t in re.split(r'(\d+)', name)]


def _discover_story_parts(zf):
    """Return [(part_name, kind, relationship_id)] for every text-bearing
    part, found through word/_rels/document.xml.rels."""
    parts = [('word/document.xml', 'body', None)]
    try:
        rels = _parse_xml(zf.read('word/_rels/document.xml.rels'))
    except KeyError:
        return parts
    names = set(zf.namelist())
    found = []
    for rel in rels.iter(f'{{{PKG_REL_NS}}}Relationship'):
        if rel.get('TargetMode') == 'External':
            continue
        kind = (rel.get('Type') or '').rsplit('/', 1)[-1]
        if kind not in STORY_KINDS:
            continue
        target = rel.get('Target') or ''
        if target.startswith('/'):
            name = target.lstrip('/')
        else:
            name = posixpath.normpath(posixpath.join('word', target))
        if name in names:
            found.append((name, kind, rel.get('Id')))
    found.sort(key=lambda t: (KIND_ORDER[t[1]], _natural_key(t[0])))
    return parts + found


def _header_footer_labels(body_root, found_parts):
    """Describe where each header and footer is used, for example
    'Header (section 1, first page)'."""
    rid_to_name = {rid: name for name, kind, rid in found_parts
                   if kind in ('header', 'footer')}
    type_words = {'default': 'default', 'first': 'first page', 'even': 'even pages'}
    uses = {}
    section = 0
    for sect in body_root.iter(_w('sectPr')):
        parent = sect.getparent()
        if parent is not None and parent.tag == _w('sectPrChange'):
            continue  # a record of earlier section properties, not a section
        section += 1
        for ref in sect:
            if ref.tag not in (_w('headerReference'), _w('footerReference')):
                continue
            name = rid_to_name.get(ref.get(f'{{{R_NS}}}id'))
            if name:
                kind = ref.get(_w('type'), 'default')
                uses.setdefault(name, []).append(
                    f'section {section}, {type_words.get(kind, kind)}')
    labels = {}
    for name, kind, _rid in found_parts:
        if kind in ('header', 'footer'):
            title = kind.capitalize()
            where = uses.get(name)
            labels[name] = (f'{title} ({"; ".join(where)})' if where else
                            f'{title} ({posixpath.basename(name)}, not used by any section)')
    return labels


def _caption_style_ids(zf):
    """Style IDs of the built-in Caption style (its ID can differ by language)."""
    ids = set()
    try:
        root = _parse_xml(zf.read('word/styles.xml'))
    except KeyError:
        return {'Caption'}
    for style in root.iter(_w('style')):
        name = style.find(_w('name'))
        if name is not None and (name.get(_w('val')) or '').strip().lower() == 'caption':
            ids.add(style.get(_w('styleId')))
    return ids or {'Caption'}


def _walk(elem):
    """Yield elem and its descendants in document order, skipping
    mc:Fallback content, which repeats the mc:Choice content for older
    readers and would otherwise be shown and counted twice."""
    yield elem
    for child in elem:
        if isinstance(child.tag, str) and child.tag != MC_FALLBACK:
            yield from _walk(child)


def _owning_paragraph(elem):
    return next(elem.iterancestors(_w('p')), None)


def _effective_rsid(run):
    """The run's own w:rsidR, otherwise its paragraph's w:rsidR."""
    rsid = run.get(_w('rsidR'))
    if rsid:
        return rsid
    para = _owning_paragraph(run)
    return para.get(_w('rsidR')) if para is not None else None


def _in_fallback(elem):
    return any(a.tag == MC_FALLBACK for a in elem.iterancestors())


def _paragraph_runs(para):
    """Runs belonging to this paragraph itself: not to a text box inside it,
    and not to an mc:Fallback copy."""
    runs = []
    for run in para.iter(_w('r')):
        for anc in run.iterancestors():
            if anc.tag == MC_FALLBACK:
                break
            if anc.tag == _w('p'):
                if anc is para:
                    runs.append(run)
                break
    return runs


def _run_text(run):
    """Visible text of a run, in order. Deleted text (w:delText) and field
    codes (w:instrText) are not visible and are left out."""
    out = []
    for child in run:
        tag = child.tag
        if tag == _w('t'):
            out.append(child.text or '')
        elif tag == _w('tab'):
            out.append('\t')
        elif tag in (_w('br'), _w('cr')):
            out.append('\n')
        elif tag == _w('noBreakHyphen'):
            out.append('-')
    return ''.join(out)


def _caption_label(para, caption_ids):
    """'Caption (Figure)' or 'Caption (Table)' when the paragraph holds a SEQ
    field (as Insert Caption creates), 'Caption' when it only uses the Caption
    style, otherwise None."""
    instr = []
    for el in para.iter(_w('instrText'), _w('fldSimple')):
        if _owning_paragraph(el) is not para or _in_fallback(el):
            continue
        if el.tag == _w('instrText'):
            instr.append(el.text or '')
        else:
            instr.append(el.get(_w('instr')) or '')
    match = _SEQ_RE.search(' '.join(instr))
    if match:
        return f'Caption ({match.group(1)})'
    pstyle = para.find(f'{_w("pPr")}/{_w("pStyle")}')
    if pstyle is not None and pstyle.get(_w('val')) in caption_ids:
        return 'Caption'
    return None


def _formatting_changes(runs):
    """[(text, typed_in, formatted_in)] for runs whose w:rsidRPr (the session
    in which the run's formatting last changed) differs from the run's
    effective w:rsidR (the session the application colours by). Adjacent
    runs with the same pair of sessions are merged."""
    out, last = [], None
    for run in runs:
        text = _run_text(run)
        formatted = run.get(_w('rsidRPr'))
        typed = _effective_rsid(run)
        if not text or not formatted or formatted == typed:
            last = None
            continue
        if last is not None and out[last][1:] == (typed, formatted):
            out[last] = (out[last][0] + text, typed, formatted)
        else:
            out.append((text, typed, formatted))
            last = len(out) - 1
    return [entry for entry in out if entry[0].strip()]


def _describe_textless_paragraph(para):
    """What a paragraph without visible text holds."""
    def own(elem):
        return _owning_paragraph(elem) is para and not _in_fallback(elem)
    found = []
    if any(own(e) for e in para.iter(_w('drawing'), _w('pict'), _w('object'))):
        found.append('picture, shape or object')
    breaks = {e.get(_w('type')) for e in para.iter(_w('br')) if own(e)}
    if 'page' in breaks:
        found.append('page break')
    if 'column' in breaks:
        found.append('column break')
    if para.find(f'{_w("pPr")}/{_w("sectPr")}') is not None:
        found.append('section break')
    return ', '.join(found) or 'nothing (blank line)'


RSID_ATTRIBUTE_MEANINGS = (
    ('rsidR', 'paragraph mark or run inserted'),
    ('rsidRPr', 'run formatting changed'),
    ('rsidP', 'paragraph formatting changed'),
    ('rsidRDefault', 'default for the runs of a paragraph'),
    ('rsidDel', 'text deleted (tracked changes)'),
    ('rsidTr', 'table row properties'),
    ('rsidSect', 'section properties'),
)


def _rsid_attribute_usage(parts):
    """{rsid: {attribute name: count}} for every w:rsid* attribute in the parts."""
    prefix = f'{{{W_NS}}}rsid'
    usage = {}
    for part in parts:
        for el in _walk(part['root']):
            for key, val in el.attrib.items():
                if key.startswith(prefix):
                    name = key.split('}', 1)[1]
                    counts = usage.setdefault(val, {})
                    counts[name] = counts.get(name, 0) + 1
    return usage


_REF_KINDS = {_w('footnoteReference'): 'footnotes',
              _w('endnoteReference'): 'endnotes',
              _w('commentReference'): 'comments'}


def _records_in(container, part_name, heading, item, caption_ids,
                page_ref=None, main_story=False, ref_map=None):
    """One record per paragraph with visible text inside *container*.

    A record says where the paragraph is (heading, item, table cell, text box,
    caption), how to find its page, its paragraph number and its text as
    (text, effective rsidR) segments.
    """
    records = []
    table_numbers, table_rows, row_cells, box_counts = {}, {}, {}, {}
    main_no = local_no = 0
    for el in _walk(container):
        if el.tag == _w('tbl'):
            table_numbers[el] = len(table_numbers) + 1
            continue
        if el.tag != _w('p'):
            continue

        chain, box = [], None
        for anc in el.iterancestors():
            if anc is container:
                break
            if anc.tag == _w('tc'):
                row = next(anc.iterancestors(_w('tr')), None)
                tbl = next(anc.iterancestors(_w('tbl')), None)
                if row is None or tbl is None:
                    continue
                if tbl not in table_rows:
                    table_rows[tbl] = [r for r in tbl.iter(_w('tr'))
                                       if next(r.iterancestors(_w('tbl')), None) is tbl]
                if row not in row_cells:
                    row_cells[row] = [c for c in row.iter(_w('tc'))
                                      if next(c.iterancestors(_w('tr')), None) is row]
                chain.append(f'Table {table_numbers.get(tbl, "?")}, '
                             f'row {table_rows[tbl].index(row) + 1}, '
                             f'cell {row_cells[row].index(anc) + 1}')
            elif anc.tag == _w('txbxContent'):
                if box is None:
                    box = anc
                chain.append('Text box')
        chain.reverse()

        if box is None and main_story:
            main_no += 1
            para_no, pref = str(main_no), ('body', main_no)
            for ref in el.iter(*_REF_KINDS):
                ref_map.setdefault((_REF_KINDS[ref.tag], ref.get(_w('id'))), main_no)
        elif box is not None:
            box_counts[box] = box_counts.get(box, 0) + 1
            para_no = f'{box_counts[box]} (text box)'
            if main_story:
                pref = ('body', main_no)  # page of the paragraph that anchors the box
                chain = [c if c != 'Text box' else f'Text box in paragraph {main_no}' for c in chain]
            else:
                pref = page_ref
        else:
            local_no += 1
            para_no, pref = str(local_no), page_ref

        caption = _caption_label(el, caption_ids)
        if caption:
            chain.append(caption)

        runs = _paragraph_runs(el)
        segments = [(_run_text(r), _effective_rsid(r)) for r in runs]
        segments = [(t, r) for t, r in segments if t]
        has_text = bool(''.join(t for t, _ in segments).strip())
        pstyle = el.find(f'{_w("pPr")}/{_w("pStyle")}')
        context = ', '.join(chain)
        location = item or heading
        if context:
            location = f'{location} – {context}'
        records.append({
            'part': part_name, 'heading': heading, 'item': item,
            'context': context, 'location': location, 'page_ref': pref,
            'para': para_no, 'para_rsid': el.get(_w('rsidR')),
            'segments': segments, 'has_text': has_text,
            # Edits the application does not colourize (listed in the report):
            'fmt_runs': _formatting_changes(runs) if has_text else [],
            'rsid_p': el.get(_w('rsidP')),
            'style': pstyle.get(_w('val')) if pstyle is not None else None,
            'contains': None if has_text else _describe_textless_paragraph(el),
        })
    return records


def _collect_story_records(parts, caption_ids):
    """Records for every story part, in preview/report order, and a map
    from (note or comment kind, id) to the body paragraph holding its mark."""
    records, ref_map = [], {}
    for part in parts:
        kind, root, name = part['kind'], part['root'], part['name']
        if kind == 'body':
            body = root.find(_w('body'))
            if body is not None:
                records += _records_in(body, name, 'Body', '', caption_ids,
                                       main_story=True, ref_map=ref_map)
        elif kind in ('header', 'footer'):
            records += _records_in(root, name, part['label'], '', caption_ids)
        elif kind in ('footnotes', 'endnotes'):
            word = 'Footnote' if kind == 'footnotes' else 'Endnote'
            number = 0
            for note in root.findall(_w(kind[:-1])):
                if note.get(_w('type')) not in (None, 'normal'):
                    continue  # separators and continuation notices
                number += 1
                records += _records_in(note, name, part['label'], f'{word} {number}',
                                       caption_ids, page_ref=(kind, note.get(_w('id'))))
        elif kind == 'comments':
            for comment in root.findall(_w('comment')):
                cid = comment.get(_w('id'))
                author = comment.get(_w('author')) or 'unknown author'
                records += _records_in(comment, name, part['label'],
                                       f'Comment {cid} – {author}', caption_ids,
                                       page_ref=('comments', cid))
    return records, ref_map


def _set_run_colour(run, hex_color):
    """Give a run a direct colour, replacing any colour (including a theme
    colour) it already has, and keeping w:rPr in schema order."""
    rpr = run.find(_w('rPr'))
    if rpr is None:
        rpr = LET.Element(_w('rPr'))
        run.insert(0, rpr)
    for old in rpr.findall(_w('color')):
        rpr.remove(old)
    color = LET.Element(_w('color'))
    color.set(_w('val'), hex_color)
    position = 0
    for index, child in enumerate(rpr):
        if child.tag in _RPR_BEFORE_COLOR:
            position = index + 1
    rpr.insert(position, color)


def _colour_story_part(root, color_map):
    """Colour every run whose effective rsidR has a colour, including runs in
    mc:Fallback copies so older readers show the same colours.

    Returns (runs coloured, text runs coloured); the second count leaves out
    runs with no visible text and mc:Fallback copies.
    """
    runs = text_runs = 0
    for run in root.iter(_w('r')):
        colour = color_map.get(_effective_rsid(run))
        if colour is None:
            continue
        _set_run_colour(run, colour)
        runs += 1
        if _run_text(run).strip() and not _in_fallback(run):
            text_runs += 1
    return runs, text_runs

# ---------------------------------------------------------------------------
# Forensic helpers
# ---------------------------------------------------------------------------
CORE_NS = {
    'cp':      'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'dc':      'http://purl.org/dc/elements/1.1/',
    'dcterms': 'http://purl.org/dc/terms/',
}
APP_NS_URI = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'

def _compute_file_hashes(path):
    """Return a dict with sha256, md5 and size for the file at *path*."""
    sha256 = hashlib.sha256()
    md5 = hashlib.md5()
    size = 0
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            sha256.update(chunk)
            md5.update(chunk)
            size += len(chunk)
    return {
        'sha256': sha256.hexdigest().upper(),
        'md5':    md5.hexdigest().upper(),
        'size':   size,
    }

def _get_text(parent, xpath, ns):
    """Helper: return the .text of the first matching element, or None."""
    if parent is None:
        return None
    elem = parent.find(xpath, ns)
    if elem is None or elem.text is None:
        return None
    return elem.text.strip() or None

def _extract_core_metadata(extracted_dir):
    """Parse docProps/core.xml; returns a dict. Missing fields are None."""
    path = os.path.join(extracted_dir, 'docProps', 'core.xml')
    meta = {
        'title':            None,
        'subject':          None,
        'creator':          None,
        'keywords':         None,
        'description':      None,
        'last_modified_by': None,
        'revision':         None,
        'created':          None,
        'modified':         None,
        'category':         None,
        'content_status':   None,
    }
    if not os.path.isfile(path):
        return meta
    try:
        root = ET.parse(path).getroot()
        meta['title']            = _get_text(root, 'dc:title',           CORE_NS)
        meta['subject']          = _get_text(root, 'dc:subject',         CORE_NS)
        meta['creator']          = _get_text(root, 'dc:creator',         CORE_NS)
        meta['keywords']         = _get_text(root, 'cp:keywords',        CORE_NS)
        meta['description']      = _get_text(root, 'dc:description',     CORE_NS)
        meta['last_modified_by'] = _get_text(root, 'cp:lastModifiedBy',  CORE_NS)
        meta['revision']         = _get_text(root, 'cp:revision',         CORE_NS)
        meta['created']          = _get_text(root, 'dcterms:created',    CORE_NS)
        meta['modified']         = _get_text(root, 'dcterms:modified',   CORE_NS)
        meta['category']         = _get_text(root, 'cp:category',        CORE_NS)
        meta['content_status']   = _get_text(root, 'cp:contentStatus',   CORE_NS)
    except Exception as exc:
        logger.warning(f'Failed to parse core.xml: {exc}')
    return meta

def _extract_app_metadata(extracted_dir):
    """Parse docProps/app.xml; returns a dict. Missing fields are None."""
    path = os.path.join(extracted_dir, 'docProps', 'app.xml')
    fields = ['Application', 'AppVersion', 'Company', 'Manager',
              'Template', 'TotalTime', 'Pages', 'Words', 'Characters',
              'CharactersWithSpaces', 'Lines', 'Paragraphs', 'DocSecurity']
    meta = {f: None for f in fields}
    if not os.path.isfile(path):
        return meta
    try:
        root = ET.parse(path).getroot()
        ns = {'a': APP_NS_URI}
        for f in fields:
            meta[f] = _get_text(root, f'a:{f}', ns)
    except Exception as exc:
        logger.warning(f'Failed to parse app.xml: {exc}')
    return meta

def _format_value(v):
    """Render a metadata value for the log; show '(not set)' if blank."""
    if v is None or v == '':
        return '(not set)'
    return v

def _now_utc_iso():
    return datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S UTC')

def _now_utc_filename_stamp():
    return datetime.now(timezone.utc).strftime('%Y%m%d-%H%M%S')

def _hex_to_rgb_triple(hex_color):
    """Convert '#RRGGBB' to '(R, G, B)' string."""
    h = hex_color.lstrip('#')
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return f'({r}, {g}, {b})'
    except Exception:
        return '(?, ?, ?)'

def _relative_luminance(r, g, b):
    """WCAG relative luminance for 0–1 RGB components."""
    def lin(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)

AUTO_COLOUR_METHOD = ('hue from MD5(rsid); lightness reduced until contrast '
                      'with white is at least 4.5:1')

def _auto_colour_for_rsid(rsid):
    """Return a deterministic '#RRGGBB' colour for *rsid*.

    The same rsid always gets the same colour, in every document and every
    session, so an editing session can be recognised across files. The hue
    comes from an MD5 hash of the rsid (so similar rsids do not get similar
    colours); saturation is kept high so the text is clearly coloured, and
    lightness is lowered until the colour has at least 4.5:1 contrast against
    a white page (the WCAG level for body text).
    """
    digest = hashlib.md5(rsid.strip().upper().encode('ascii', 'ignore')).digest()
    hue = int.from_bytes(digest[0:2], 'big') / 65536.0
    sat = 0.70 + (digest[2] / 255.0) * 0.25          # 0.70 – 0.95
    light = 0.30 + (digest[3] / 255.0) * 0.15        # 0.30 – 0.45
    while True:
        rgb = [round(c * 255) for c in colorsys.hls_to_rgb(hue, light, sat)]
        lum = _relative_luminance(*(c / 255.0 for c in rgb))
        if 1.05 / (lum + 0.05) >= 4.5 or light <= 0.05:
            break
        light -= 0.02
    return '#{:02X}{:02X}{:02X}'.format(*rgb)

def _section(title):
    """Format a forensic-style section banner."""
    dashes = '-' * max(0, 80 - len(title) - 6)
    return f'----- {title} {dashes}'

# ---------------------------------------------------------------------------
# Custom widgets
# ---------------------------------------------------------------------------
class RibbonButton(tk.Button):
    def __init__(self, parent, **kw):
        kw.setdefault('bg', C['ribbon_bg'])
        kw.setdefault('fg', C['ribbon_fg'])
        kw.setdefault('activebackground', C['ribbon_btn_hover'])
        kw.setdefault('activeforeground', C['ribbon_fg'])
        kw.setdefault('relief', tk.FLAT)
        kw.setdefault('bd', 0)
        kw.setdefault('padx', 16)
        kw.setdefault('pady', 6)
        kw.setdefault('cursor', 'hand2')
        kw.setdefault('font', ('Segoe UI', 9))
        super().__init__(parent, **kw)
        self.bind('<Enter>', lambda e: self.config(bg=C['ribbon_btn_hover']))
        self.bind('<Leave>', lambda e: self.config(bg=C['ribbon_bg']))
        self.bind('<ButtonPress-1>', lambda e: self.config(bg=C['ribbon_btn_press']))
        self.bind('<ButtonRelease-1>', lambda e: self.config(bg=C['ribbon_btn_hover']))

class SidebarButton(tk.Button):
    def __init__(self, parent, **kw):
        kw.setdefault('bg', C['ribbon_bg'])
        kw.setdefault('fg', C['ribbon_fg'])
        kw.setdefault('activebackground', C['ribbon_btn_hover'])
        kw.setdefault('activeforeground', C['ribbon_fg'])
        kw.setdefault('relief', tk.FLAT)
        kw.setdefault('bd', 0)
        kw.setdefault('padx', 10)
        kw.setdefault('pady', 5)
        kw.setdefault('cursor', 'hand2')
        kw.setdefault('font', ('Segoe UI', 8))
        super().__init__(parent, **kw)
        self.bind('<Enter>', lambda e: self.config(bg=C['ribbon_btn_hover']))
        self.bind('<Leave>', lambda e: self.config(bg=C['ribbon_bg']))

class RsidRow(tk.Frame):
    def __init__(self, parent, rsid, count, on_pick, on_reset, row_index, **kw):
        bg = C['row_bg'] if row_index % 2 == 0 else C['row_bg_alt']
        super().__init__(parent, bg=bg, **kw)
        self._bg = bg
        self.rsid = rsid

        self.swatch = tk.Canvas(self, width=22, height=22,
                                bg=bg, highlightthickness=1,
                                highlightbackground=C['row_border'],
                                cursor='hand2')
        self.swatch.pack(side=tk.LEFT, padx=(8, 6), pady=6)
        self._draw_swatch(C['swatch_empty'])
        self.swatch.bind('<Button-1>', lambda e: on_pick(rsid))

        self.lbl_frame = tk.Frame(self, bg=bg)
        self.lbl_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=6)

        self.rsid_lbl = tk.Label(self.lbl_frame, text=rsid,
                                 font=('Consolas', 9, 'bold'),
                                 bg=bg, fg=C['row_fg'], cursor='hand2')
        self.rsid_lbl.pack(anchor=tk.W)
        self.rsid_lbl.bind('<Button-1>', lambda e: on_pick(rsid))

        self.count_lbl = tk.Label(self.lbl_frame,
                                  text=f'{count} occurrence{"s" if count != 1 else ""}',
                                  font=('Segoe UI', 7),
                                  bg=bg, fg=C['text_muted'])
        self.count_lbl.pack(anchor=tk.W)

        self.reset_lbl = tk.Label(self, text='Reset',
                                  font=('Segoe UI', 8, 'underline'),
                                  bg=bg, fg=C['reset_fg'], cursor='hand2')
        self.reset_lbl.pack(side=tk.RIGHT, padx=(4, 10))
        self.reset_lbl.bind('<Button-1>', lambda e: on_reset(rsid))

        for widget in (self, self.lbl_frame, self.rsid_lbl,
                       self.count_lbl, self.swatch, self.reset_lbl):
            widget.bind('<Enter>', self._on_enter)
            widget.bind('<Leave>', self._on_leave)

    def _draw_swatch(self, color):
        self.swatch.delete('all')
        self.swatch.create_rectangle(2, 2, 20, 20, fill=color,
                                     outline=C['row_border'])

    def set_color(self, hex_color):
        self._draw_swatch(hex_color)
        self.swatch.config(highlightbackground='#888888')

    def clear_color(self):
        self._draw_swatch(C['swatch_empty'])
        self.swatch.config(highlightbackground=C['row_border'])

    def _on_enter(self, _e):
        self._set_row_bg(C['row_hover'])

    def _on_leave(self, _e):
        # <Leave> also fires when the pointer moves from the row onto one of
        # its own child widgets. Only revert to the base colour if the pointer
        # has genuinely left this row, otherwise the background flickers
        # back to white as the mouse moves across the row.
        x, y = self.winfo_pointerxy()
        widget = self.winfo_containing(x, y)
        while widget is not None:
            if widget is self:
                return
            widget = getattr(widget, 'master', None)
        self._set_row_bg(self._bg)

    def _set_row_bg(self, color):
        # Recolour every part of the row, including lbl_frame (the container
        # behind the rsid/count labels) so the hover fill is solid with no
        # white showing through.
        for w in (self, self.lbl_frame, self.swatch,
                  self.rsid_lbl, self.count_lbl, self.reset_lbl):
            try:
                w.config(bg=color)
            except Exception:
                pass

def _reveal_in_file_manager(path):
    """Open the folder holding *path* in the system file manager, with the
    file selected where the platform supports it."""
    path = os.path.normpath(os.path.abspath(path))
    folder = os.path.dirname(path)
    system = platform.system()
    if system == 'Windows':
        if os.path.exists(path):
            subprocess.Popen(['explorer', '/select,', path])
        else:
            os.startfile(folder)
    elif system == 'Darwin':
        subprocess.Popen(['open', '-R', path] if os.path.exists(path) else ['open', folder])
    else:
        subprocess.Popen(['xdg-open', folder])


def _open_with_default_app(path):
    """Open a file with the application the system associates with it
    (Microsoft Word, for a .docx report)."""
    system = platform.system()
    if system == 'Windows':
        os.startfile(path)
    elif system == 'Darwin':
        subprocess.Popen(['open', path])
    else:
        subprocess.Popen(['xdg-open', path])


class FilesCreatedDialog(tk.Toplevel):
    """Modal window listing the files an action created, with Open Folder
    (opens the folder of the first file listed) and Close."""

    def __init__(self, parent, title, heading, files):
        # files: list of (description, path) or (description, None, message).
        # A path of None with no message means the file could not be written;
        # the earlier warning gave the reason.
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.configure(bg=C['page_bg'])
        self.resizable(False, False)
        self.transient(parent)

        tk.Label(self, text=heading, font=('Segoe UI', 10, 'bold'),
                 bg=C['ribbon_bg'], fg=C['ribbon_fg'], padx=16, pady=10,
                 anchor=tk.W).pack(fill=tk.X)

        body = tk.Frame(self, bg=C['page_bg'], padx=16, pady=8)
        body.pack(fill=tk.BOTH, expand=True)
        self._folder_target = None
        for entry in files:
            description, file_path = entry[0], entry[1]
            message = entry[2] if len(entry) > 2 else None
            tk.Label(body, text=description, font=('Segoe UI', 8),
                     bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W).pack(fill=tk.X, pady=(8, 0))
            if file_path:
                if self._folder_target is None:
                    self._folder_target = file_path
                tk.Label(body, text=os.path.basename(file_path), font=('Segoe UI', 9, 'bold'),
                         bg=C['page_bg'], fg=C['row_fg'], anchor=tk.W).pack(fill=tk.X)
                tk.Label(body, text=os.path.dirname(file_path), font=('Segoe UI', 8),
                         bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W,
                         justify=tk.LEFT, wraplength=520).pack(fill=tk.X)
            elif message:
                tk.Label(body, text=message, font=('Segoe UI', 9, 'italic'),
                         bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W,
                         justify=tk.LEFT, wraplength=520).pack(fill=tk.X)
            else:
                tk.Label(body, text='Not written. See the warning shown before this window.',
                         font=('Segoe UI', 9), bg=C['page_bg'], fg='#A4262C',
                         anchor=tk.W).pack(fill=tk.X)

        bar = tk.Frame(self, bg=C['sidebar_bg'], padx=16, pady=10)
        bar.pack(fill=tk.X)
        close_btn = RibbonButton(bar, text='Close', command=self.destroy)
        close_btn.pack(side=tk.RIGHT)
        if self._folder_target:
            RibbonButton(bar, text='Open Folder', command=self._open_folder).pack(side=tk.RIGHT, padx=(0, 8))

        self.bind('<Escape>', lambda e: self.destroy())
        self.protocol('WM_DELETE_WINDOW', self.destroy)

        # Centre over the main window, then make the window modal.
        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 420)
        x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f'{width}x{self.winfo_reqheight()}+{max(x, 0)}+{max(y, 0)}')
        self.deiconify()
        self.grab_set()
        close_btn.focus_set()
        self.wait_window()

    def _open_folder(self):
        try:
            _reveal_in_file_manager(self._folder_target)
        except Exception as exc:
            logger.exception('Could not open folder')
            messagebox.showerror('Open Folder', f'Could not open the folder:\n{exc}', parent=self)
            return
        self.destroy()


# ---------------------------------------------------------------------------
# Main WordRsidColorizer Application
# ---------------------------------------------------------------------------
class WordRsidColorizer:
    def __init__(self, root):
        self.root = root
        self.root.title(f'{APP_NAME}  v{APP_VERSION}')
        self.root.geometry('1280x820')
        self.root.minsize(900, 600)
        self.root.configure(bg=C['app_bg'])

        self.current_file = None
        self.exam_log_path = None         # examination log of the open document
        self.report_path = None           # RSID report generated for the open document
        self.report_btn = None            # ribbon button: Generate Report / Open Report
        self.rsid_colors = {}
        self.auto_assigned = set()       # rsids whose current colour came from auto-colour
        self.auto_excluded = set()       # rsids reset while auto-colour is on: left uncoloured
        self.auto_colour_var = None      # BooleanVar for the auto-colour checkbox
        self.rsid_rows = {}
        self.rsid_dividers = {}          # divider frames keyed by rsid, for filter show/hide
        self.rsid_order = []             # rsid values in display order, for filter re-pack
        self.filter_var = None           # StringVar for the filter entry
        self.filter_clear_btn = None     # '×' label shown when filter is non-empty
        self.rsid_counts = {}            
        self.parts = []                  # story parts: body, headers, footers, notes, comments
        self.records = []                # one record per paragraph with visible text
        self.ref_map = {}                # (kind, id) -> body paragraph with the note/comment mark
        self.last_save_stats = {}        # part name -> text runs coloured in the last save
        self.temp_dir = None
        self._cached_page_map = {}

        # Forensic state
        self.source_hashes = None        
        self.source_metadata_core = {}
        self.source_metadata_app = {}

        self.namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }
        ET.register_namespace('w', self.namespaces['w'])

        self._build_ui()
        atexit.register(self._cleanup_temp)

    def _build_menu(self):
        """Build the application window top menubar hierarchy."""
        self.menubar = tk.Menu(self.root)
        self.report_menu = tk.Menu(self.menubar, tearoff=0)
        self.report_menu.add_command(label='Generate RSID Report…', command=self.generate_report)
        self.menubar.add_cascade(label='Reports', menu=self.report_menu)
        self.root.config(menu=self.menubar)


    def _build_paragraph_page_map(self):
        """
        Returns {paragraph_number: page_number}. Requires Microsoft Word and pywin32.
        The mapping is generated once per report and cached to minimize COM calls.
        """
        if hasattr(self, "_cached_page_map") and self._cached_page_map:
            return self._cached_page_map

        page_map = {}
        if win32com is None or not self.current_file:
            return page_map

        word = None
        doc = None
        try:
            word = win32com.client.DispatchEx('Word.Application')
            word.Visible = False
            word.ScreenUpdating = False
            word.DisplayAlerts = False

            doc = word.Documents.Open(
                os.path.abspath(self.current_file),
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False
            )

            wdActiveEndAdjustedPageNumber = 1
            para_count = doc.Paragraphs.Count

            for idx in range(1, para_count + 1):
                page_map[idx] = doc.Paragraphs(idx).Range.Information(
                    wdActiveEndAdjustedPageNumber
                )

            self._cached_page_map = page_map

        except Exception as exc:
            logger.warning(f'Unable to determine page numbers: {exc}')
        finally:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()

        return page_map

        word = None
        doc = None
        try:
            word = win32com.client.Dispatch('Word.Application')
            word.Visible = False
            doc = word.Documents.Open(os.path.abspath(self.current_file), ReadOnly=True)

            wdActiveEndAdjustedPageNumber = 1
            for idx in range(1, doc.Paragraphs.Count + 1):
                rng = doc.Paragraphs(idx).Range
                page_map[idx] = rng.Information(wdActiveEndAdjustedPageNumber)
        except Exception as exc:
            logger.warning(f'Unable to determine page numbers: {exc}')
        finally:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()

        return page_map

    def generate_report(self):
        """Forensic report: for each active rsidR value, the text it covers in
        the body, headers, footers, footnotes, endnotes and comments."""
        if not self.current_file or not self.parts:
            messagebox.showwarning('Warning', 'No document loaded.')
            return

        base = os.path.splitext(os.path.basename(self.current_file))[0]
        save_path = filedialog.asksaveasfilename(
            title='Save RSID Report',
            defaultextension='.docx',
            initialdir=os.path.dirname(self.current_file),
            initialfile=f'{base}_rsid_report_{_now_utc_filename_stamp()}.docx',
            filetypes=[('Word Documents', '*.docx'), ('All Files', '*.*')])
        if not save_path:
            return
        if os.path.abspath(save_path) == os.path.abspath(self.current_file):
            messagebox.showerror('Report Error', 'Choose a different file name: the source '
                                 'document must not be overwritten.')
            return

        try:
            doc = Document()
            doc.add_heading('RSID Forensic Mapping Report', level=0)
            doc.add_paragraph(f'Source Document File: {os.path.basename(self.current_file)}')
            md5_str = self.source_hashes['md5'] if self.source_hashes else 'Unknown'
            doc.add_paragraph(f'Source Document MD5: {md5_str}')
            doc.add_paragraph(f'Generated on Reference Time: {datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")}')
            doc.add_paragraph(f'Generated by: {APP_NAME} v{APP_VERSION}')
            doc.add_paragraph('Parts examined: ' + '; '.join(
                f'{p["label"]} ({p["name"]})' for p in self.parts))
            doc.add_paragraph(
                'Location gives the part of the document that holds the text (body, header, footer, '
                'footnote, endnote or comment) and, where relevant, its table cell, text box or caption. '
                'Paragraph # counts body paragraphs from the start of the document; for a text box, header, '
                'footer, note or comment it counts paragraphs within that item. Page # for a footnote, '
                'endnote or comment is the page of its reference mark in the body, and for a text box the '
                'page of the paragraph it is anchored to. Headers and footers appear on several pages and '
                'show "—". Page numbers need Microsoft Word; "?" means a page could not be determined.')

            page_map = self._build_paragraph_page_map()
            self._add_uncolourized_section(doc, page_map)
            doc.add_heading('Text by rsidR Value', level=1)
            active_rsids = sorted(r for r, c in self.rsid_counts.items() if c > 0)

            for rsid in active_rsids:
                rows = []
                for rec in self.records:
                    text = ''.join(t for t, r in rec['segments'] if r == rsid)
                    if not text.strip() and rec['para_rsid'] == rsid:
                        text = ''.join(t for t, _ in rec['segments'])
                    text = text.strip()
                    if text:
                        rows.append((rec['location'], self._page_for(rec['page_ref'], page_map),
                                     rec['para'], text))
                if not rows:
                    continue
                doc.add_heading(f'RSID Value Reference: {rsid}', level=2)
                table = doc.add_table(rows=1, cols=4)
                table.style = 'Table Grid'
                for cell, title in zip(table.rows[0].cells,
                                       ('Location', 'Page #', 'Paragraph #', 'Extracted Text Segments')):
                    cell.text = title
                for row in rows:
                    for cell, value in zip(table.add_row().cells, row):
                        cell.text = str(value)

            doc.save(save_path)
            self.report_path = os.path.abspath(save_path)
            self._update_report_button()
            FilesCreatedDialog(self.root, 'RSID Report Saved',
                               'The RSID report has been saved.',
                               [('RSID report', os.path.abspath(save_path))])
        except Exception as exc:
            logger.exception('Failed to generate report')
            messagebox.showerror('Report Error', f'Failed to generate report framework:\n{exc}')

    def _uncolourized_edits(self):
        """Edits the application records but does not colourize: text
        formatted in a different session, paragraph formatting changed in a
        different session, paragraphs without text, and sessions that left
        no visible text."""
        formatted = [(rec, text, typed, fmt) for rec in self.records
                     for text, typed, fmt in rec['fmt_runs']]
        para_formatted = [rec for rec in self.records
                          if rec['rsid_p'] and rec['para_rsid'] and rec['rsid_p'] != rec['para_rsid']]
        textless = [rec for rec in self.records if not rec['has_text']]
        visible = {r for rec in self.records for t, r in rec['segments'] if t.strip()}
        usage = _rsid_attribute_usage(self.parts)
        no_text_sessions = [(rsid, usage.get(rsid, {})) for rsid in sorted(self.rsid_counts)
                            if rsid not in visible]
        return formatted, para_formatted, textless, no_text_sessions

    def _add_uncolourized_section(self, doc, page_map):
        """Report section listing edits that are not colourized, for manual
        review by a qualified examiner."""
        formatted, para_formatted, textless, no_text_sessions = self._uncolourized_edits()

        def table(headers, rows):
            t = doc.add_table(rows=1, cols=len(headers))
            t.style = 'Table Grid'
            for cell, title in zip(t.rows[0].cells, headers):
                cell.text = title
            for row in rows:
                for cell, value in zip(t.add_row().cells, row):
                    cell.text = str(value)

        def excerpt(rec, limit=100):
            text = ''.join(t for t, _ in rec['segments']).strip()
            return text if len(text) <= limit else text[:limit].rstrip() + '\u2026'

        doc.add_heading('Edits Not Colourized by This Application', level=1)
        doc.add_paragraph(
            'The application deals with the text: it colours text by the session in which it was typed '
            '(its effective rsidR). Word also records sessions that changed formatting or added paragraphs '
            'without text. The application does not colourize these edits. They are listed here so that a '
            'qualified examiner can manually examine the formatting applied in a different session.')
        doc.add_paragraph(
            'These attributes record only the last session in which formatting changed. They do not say '
            'what changed (for example bold or a different font), and their absence does not prove that '
            'no later formatting took place.')

        doc.add_heading('Text formatted in a different session', level=2)
        if formatted:
            table(('Location', 'Page #', 'Paragraph #', 'Text', 'Typed in (rsidR)', 'Formatted in (rsidRPr)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    text.strip(), typed, fmt) for rec, text, typed, fmt in formatted])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Paragraph formatting changed in a different session', level=2)
        if para_formatted:
            table(('Location', 'Page #', 'Paragraph #', 'Paragraph (style)', 'Paragraph rsidR',
                   'Formatted in (rsidP)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    (excerpt(rec) or '(no text)') + (f' [{rec["style"]}]' if rec['style'] else ''),
                    rec['para_rsid'], rec['rsid_p']) for rec in para_formatted])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Paragraphs without text', level=2)
        if textless:
            table(('Location', 'Page #', 'Paragraph #', 'Contains', 'Added in (rsidR)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    rec['contains'], rec['para_rsid'] or '') for rec in textless])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Sessions that left no visible text', level=2)
        doc.add_paragraph(
            'rsidR values listed in word/settings.xml that are not the effective rsidR of any visible '
            'text. Their edits may be formatting, paragraphs without text, or text later deleted. '
            'Attributes: ' + '; '.join(f'{name}: {meaning}' for name, meaning in RSID_ATTRIBUTE_MEANINGS) + '.')
        if no_text_sessions:
            table(('rsidR value', 'Where it appears'),
                  [(rsid, ', '.join(f'{name} \u00d7{count}' for name, count in sorted(attrs.items()))
                    or 'Not found in any part examined') for rsid, attrs in no_text_sessions])
        else:
            doc.add_paragraph('None found.')

    def _page_for(self, page_ref, page_map):
        """Page number for a record: its own body paragraph, the paragraph
        holding a note or comment mark, or '—' for headers and footers."""
        if page_ref is None:
            return '—'
        kind, key = page_ref
        if kind == 'body':
            return page_map.get(key, '?')
        para_no = self.ref_map.get((kind, key))
        return page_map.get(para_no, '?') if para_no else '?'

    def _build_ui(self):
        ribbon = tk.Frame(self.root, bg=C['ribbon_bg'], height=48)
        ribbon.pack(fill=tk.X, side=tk.TOP)
        ribbon.pack_propagate(False)

        tk.Label(ribbon, text='W  rsidR Colorizer',
                 font=('Segoe UI', 12, 'bold'),
                 bg=C['ribbon_bg'], fg=C['ribbon_fg'],
                 padx=16).pack(side=tk.LEFT, pady=8)

        tk.Frame(ribbon, bg='#4A72B0', width=1).pack(side=tk.LEFT, fill=tk.Y, pady=8)

        RibbonButton(ribbon, text='Open Document', command=self.select_file).pack(side=tk.LEFT, padx=(12, 2), pady=8)
        RibbonButton(ribbon, text='Save As…', command=self.save_document_as).pack(side=tk.LEFT, padx=2, pady=8)
        self.report_btn = RibbonButton(ribbon, text='Generate Report', command=self.report_action)
        self.report_btn.pack(side=tk.LEFT, padx=(12, 2), pady=8)

        status_bar = tk.Frame(self.root, bg=C['status_bg'], height=26)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        self.status_var = tk.StringVar(value='No document loaded')
        tk.Label(status_bar, textvariable=self.status_var,
                 font=('Segoe UI', 8), bg=C['status_bg'],
                 fg=C['status_fg'], padx=12, anchor=tk.W).pack(fill=tk.X, expand=True, pady=4)

        self.file_strip = tk.Frame(self.root, bg='#1E4480', height=28)
        self.file_strip.pack(fill=tk.X)
        self.file_strip.pack_propagate(False)

        self.file_label = tk.Label(self.file_strip, text='', font=('Segoe UI', 8),
                                   bg='#1E4480', fg='#BED0F0', padx=14, anchor=tk.W)
        self.file_label.pack(fill=tk.X, expand=True, pady=5)

        content = tk.Frame(self.root, bg=C['app_bg'])
        content.pack(fill=tk.BOTH, expand=True)

        self._build_sidebar(content)
        tk.Frame(content, bg=C['divider'], width=1).pack(side=tk.LEFT, fill=tk.Y)
        self._build_preview(content)

    def _build_sidebar(self, parent):
        sidebar = tk.Frame(parent, bg=C['sidebar_bg'], width=290)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        hdr = tk.Frame(sidebar, bg=C['sidebar_header_bg'], height=36)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text='rsidR VALUES', font=('Segoe UI', 8, 'bold'),
                 bg=C['sidebar_header_bg'], fg=C['sidebar_header_fg'], padx=12).pack(side=tk.LEFT, pady=8)

        SidebarButton(hdr, text='Clear All', command=self.clear_all_colors, padx=8, pady=3,
                      font=('Segoe UI', 8)).pack(side=tk.RIGHT, padx=8, pady=6)

        # ── Auto-colour toggle ────────────────────────────────────────────────
        # Its own row: a third control in the header would crowd the 290 px
        # sidebar, and a checkbox shows clearly whether auto-colour is on.
        auto_bar = tk.Frame(sidebar, bg=C['sidebar_bg'])
        auto_bar.pack(fill=tk.X, padx=8, pady=(6, 0))
        self.auto_colour_var = tk.BooleanVar(value=False)
        tk.Checkbutton(auto_bar, text='Auto-colour  (your own choices are kept)',
                       variable=self.auto_colour_var,
                       command=self.toggle_auto_colours,
                       font=('Segoe UI', 8), bg=C['sidebar_bg'], fg=C['row_fg'],
                       activebackground=C['sidebar_bg'], selectcolor='#FFFFFF',
                       cursor='hand2', anchor=tk.W).pack(side=tk.LEFT)

        # ── Filter bar ────────────────────────────────────────────────────────
        filter_bar = tk.Frame(sidebar, bg=C['sidebar_bg'])
        filter_bar.pack(fill=tk.X, padx=8, pady=(6, 0))

        tk.Label(filter_bar, text='Filter:',
                 font=('Segoe UI', 8), bg=C['sidebar_bg'],
                 fg=C['text_muted']).pack(side=tk.LEFT, padx=(0, 4))

        self.filter_var = tk.StringVar()
        self.filter_var.trace_add('write', lambda *_: self._apply_filter())

        # Bordered frame that visually wraps the entry + clear button together
        filter_entry_frame = tk.Frame(filter_bar, bg='#FFFFFF',
                                      highlightbackground=C['sidebar_border'],
                                      highlightthickness=1)
        filter_entry_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)

        filter_entry = tk.Entry(
            filter_entry_frame, textvariable=self.filter_var,
            font=('Consolas', 9), bg='#FFFFFF', fg=C['row_fg'],
            relief=tk.FLAT, bd=0, insertbackground=C['row_fg'])
        filter_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0), ipady=4)

        self.filter_clear_btn = tk.Label(
            filter_entry_frame, text='×',
            font=('Segoe UI', 10, 'bold'), bg='#FFFFFF',
            fg=C['text_muted'], cursor='hand2', padx=5)
        self.filter_clear_btn.bind('<Button-1>', lambda e: self._clear_filter())
        # Revealed by _apply_filter once the entry is non-empty

        tk.Frame(sidebar, bg=C['sidebar_border'], height=1).pack(fill=tk.X, pady=(6, 0))

        scroll_wrapper = tk.Frame(sidebar, bg=C['sidebar_bg'])
        scroll_wrapper.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(scroll_wrapper, bg=C['sidebar_bg'], highlightthickness=0)
        # Pack the scrollbar before the expanding canvas so it remains visible.
        self.rsid_scrollbar = ttk.Scrollbar(scroll_wrapper, orient='vertical', command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas, bg=C['sidebar_bg'])

        self.scrollable_frame.bind('<Configure>', lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor='nw')
        self.canvas.configure(yscrollcommand=self.rsid_scrollbar.set)

        self.rsid_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.canvas.bind('<MouseWheel>', self._on_mousewheel)
        self.canvas.bind('<Button-4>', self._on_mousewheel)
        self.canvas.bind('<Button-5>', self._on_mousewheel)
        self.canvas.bind('<Configure>', self._on_canvas_configure)

        self.sidebar_placeholder = tk.Label(
            self.scrollable_frame, text='Open a document to\nview rsidR values.',
            font=('Segoe UI', 9), bg=C['sidebar_bg'], fg=C['text_muted'], justify=tk.CENTER)
        self.sidebar_placeholder.pack(pady=40)

    def _build_preview(self, parent):
        preview_outer = tk.Frame(parent, bg=C['preview_bg'])
        preview_outer.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        prev_hdr = tk.Frame(preview_outer, bg='#E0E0E0', height=32)
        prev_hdr.pack(fill=tk.X)
        prev_hdr.pack_propagate(False)
        tk.Label(prev_hdr, text='DOCUMENT PREVIEW', font=('Segoe UI', 8, 'bold'),
                 bg='#E0E0E0', fg='#555555', padx=14).pack(side=tk.LEFT, pady=8)

        page_frame = tk.Frame(preview_outer, bg=C['preview_bg'])
        page_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=16)

        shadow = tk.Frame(page_frame, bg=C['page_shadow'])
        shadow.pack(fill=tk.BOTH, expand=True)

        page = tk.Frame(shadow, bg=C['page_bg'])
        page.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)

        self.preview_text = scrolledtext.ScrolledText(
            page, wrap=tk.WORD, state=tk.DISABLED, font=('Cambria', 11), bg=C['page_bg'], fg='#1A1A1A',
            relief=tk.FLAT, bd=0, padx=32, pady=24, selectbackground='#BDD7EE')
        self.preview_text.pack(fill=tk.BOTH, expand=True)

    def _on_mousewheel(self, event):
        if event.delta:
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        else:
            if event.num == 4:
                self.canvas.yview_scroll(-1, 'units')
            elif event.num == 5:
                self.canvas.yview_scroll(1, 'units')

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.canvas_window, width=event.width)

    def _bind_mousewheel_recursive(self, widget):
        """Recursively binds scroll events up to the canvas component framework."""
        widget.bind('<MouseWheel>', self._on_mousewheel)
        widget.bind('<Button-4>', self._on_mousewheel)
        widget.bind('<Button-5>', self._on_mousewheel)
        for child in widget.winfo_children():
            self._bind_mousewheel_recursive(child)

    def select_file(self):
        path = filedialog.askopenfilename(
            title='Select Word Document',
            filetypes=[('Word Documents', '*.docx'), ('All Files', '*.*')])
        if path:
            self.current_file = os.path.abspath(path)
            self.rsid_colors.clear()
            self.auto_assigned.clear()
            self.auto_excluded.clear()
            filename = os.path.basename(self.current_file)
            self.file_label.config(text=f'  {filename}')
            self.root.title(f'{APP_NAME}  v{APP_VERSION}  –  {filename}')
            self.load_document()

    def load_document(self):
        self.exam_log_path = None
        self.report_path = None
        self._update_report_button()
        try:
            if self.temp_dir:
                shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = tempfile.mkdtemp()
            # The page map belongs to one document: without this, a report on
            # a second document would reuse the first document's page numbers.
            self._cached_page_map = {}

            self.source_hashes = _compute_file_hashes(self.current_file)

            with zipfile.ZipFile(self.current_file, 'r') as z:
                z.extractall(self.temp_dir)

            self.file_label.config(text=f'  {os.path.basename(self.current_file)}    |    MD5: {self.source_hashes["md5"]}')

            self.source_metadata_core = _extract_core_metadata(self.temp_dir)
            self.source_metadata_app  = _extract_app_metadata(self.temp_dir)

            settings_path = os.path.join(self.temp_dir, 'word', 'settings.xml')
            rsid_values = self.extract_rsid_values(settings_path)
            self.load_story_parts()

            self.rsid_counts = self.count_rsid_usage(rsid_values)
            self.create_rsid_rows(rsid_values)
            if self.auto_colour_var is not None and self.auto_colour_var.get():
                self._apply_auto_colours()
            self.update_preview()
            self._update_status()

            log_path = self._write_examination_log()
            self.exam_log_path = log_path
            if log_path:
                self.status_var.set(
                    f'  {self.status_var.get().strip()}   •   '
                    f'Examination log: {os.path.basename(log_path)}')

            self._offer_report()
        except Exception as exc:
            logger.exception('Failed to load document')
            messagebox.showerror('Error', f'Failed to load document:\n{exc}')

    def _update_report_button(self):
        if self.report_btn is not None:
            self.report_btn.config(text='Open Report' if self.report_path else 'Generate Report')

    def report_action(self):
        """Ribbon button: open the report already generated for this document,
        or generate one. The report does not depend on colours, so one report
        per opened document is enough; reopening the document starts afresh."""
        if not self.report_path:
            self.generate_report()
            return
        if os.path.isfile(self.report_path):
            try:
                _open_with_default_app(self.report_path)
            except Exception as exc:
                logger.exception('Could not open report')
                messagebox.showerror('Open Report', f'Could not open the report:\n{self.report_path}\n\n{exc}')
            return
        missing = self.report_path
        self.report_path = None
        self._update_report_button()
        if messagebox.askyesno(
                'Report Not Found',
                f'The RSID report generated for this document can no longer be found:\n{missing}\n\n'
                'It may have been moved, renamed or deleted. Generate a new report?',
                parent=self.root):
            self.generate_report()

    def _offer_report(self):
        """After a document opens, offer to generate the RSID report, which
        helps the examiner decide which rsidR values to colour."""
        if not self.parts:
            return
        if messagebox.askyesno(
                'Generate RSID Report?',
                'Would you like to generate an RSID report for this document now?\n\n'
                'The report lists the text associated with each rsidR value, with its '
                'location, page and paragraph, to help you decide which values to colour.\n\n'
                'Page numbers need Microsoft Word and can take a moment on long documents. '
                'You can also generate the report later with Generate Report.',
                parent=self.root):
            self.generate_report()

    def save_document_as(self):
        if not self.current_file or not self.parts:
            messagebox.showwarning('Warning', 'No document loaded.')
            return
        # Suggest a new, timestamped name so earlier colourized copies are kept
        # unless the user deliberately picks an existing file (the dialog then
        # asks before replacing it).
        base = os.path.splitext(os.path.basename(self.current_file))[0]
        save_path = filedialog.asksaveasfilename(
            title='Save Colourized Copy As', defaultextension='.docx',
            initialdir=os.path.dirname(self.current_file),
            initialfile=f'{base}_colourized_{_now_utc_filename_stamp()}.docx',
            filetypes=[('Word Documents', '*.docx'), ('All Files', '*.*')])
        if save_path:
            self._write_document(save_path)

    def _write_document(self, save_path):
        try:
            if os.path.abspath(save_path) == os.path.abspath(self.current_file):
                messagebox.showerror('Save Error', 'Choose a different file name: the source '
                                     'document must not be overwritten.')
                return
            modified, self.last_save_stats = self.build_modified_parts()
            with zipfile.ZipFile(self.current_file, 'r') as zip_in, \
                 zipfile.ZipFile(save_path, 'w') as zip_out:
                for item in zip_in.infolist():
                    if item.filename in modified:
                        info = zipfile.ZipInfo(filename=item.filename, date_time=item.date_time)
                        zip_out.writestr(info, modified[item.filename], compress_type=item.compress_type)
                    else:
                        zip_out.writestr(item, zip_in.read(item.filename))

            out_path = os.path.abspath(save_path)
            logger.info(f'Document saved to {out_path}')

            output_hashes = _compute_file_hashes(out_path)
            log_path = self._write_colourization_log(out_path, output_hashes)
            files = [('Colourized document', out_path),
                     ('Colourization log', log_path)]
            if self.exam_log_path:
                files.append(('Examination log (written when the source document was opened)',
                              self.exam_log_path))
            if self.report_path and os.path.isfile(self.report_path):
                files.append(('RSID report (generated earlier for this document)', self.report_path))
            elif self.report_path:
                files.append(('RSID report', None,
                              f'Generated earlier but can no longer be found: {self.report_path}'))
            else:
                files.append(('RSID report', None,
                              'Not generated for this document yet. Use Generate Report to create it.'))
            FilesCreatedDialog(self.root, 'Colourized Copy Saved',
                               'The colourized copy has been saved.', files)
        except Exception as exc:
            logger.exception('Failed to save document')
            messagebox.showerror('Save Error', f'Failed to save document:\n{exc}')

    def extract_rsid_values(self, settings_path):
        rsid_values = set()
        try:
            root = ET.parse(settings_path).getroot()
            rsids_elem = root.find('.//w:rsids', self.namespaces)
            if rsids_elem is not None:
                rsid_root = rsids_elem.find('./w:rsidRoot', self.namespaces)
                if rsid_root is not None:
                    val = rsid_root.get(f'{{{self.namespaces["w"]}}}val')
                    if val:
                        rsid_values.add(val)
                for tag in ('w:rsid', 'w:rsidR'):
                    for elem in rsids_elem.findall(f'./{tag}', self.namespaces):
                        val = elem.get(f'{{{self.namespaces["w"]}}}val')
                        if val:
                            rsid_values.add(val)
            else:
                logger.warning('No <w:rsids> element found in settings.xml')
            logger.info(f'Extracted {len(rsid_values)} rsid values')
        except Exception as exc:
            logger.exception('Error extracting rsid values')
        return sorted(rsid_values)

    def load_story_parts(self):
        """Read every text-bearing part of the package: the body, headers,
        footers, footnotes, endnotes and comments."""
        with zipfile.ZipFile(self.current_file, 'r') as zf:
            found = _discover_story_parts(zf)
            parts = [{'name': name, 'kind': kind, 'root': _parse_xml(zf.read(name))}
                     for name, kind, _rid in found]
            caption_ids = _caption_style_ids(zf)
        labels = _header_footer_labels(parts[0]['root'], found)
        for part in parts:
            part['label'] = labels.get(part['name']) or KIND_HEADINGS.get(part['kind'], part['name'])
        self.parts = parts
        self.records, self.ref_map = _collect_story_records(parts, caption_ids)
        logger.info('Story parts loaded: ' + ', '.join(p['name'] for p in parts))

    def count_rsid_usage(self, rsid_values):
        """Count w:rsidR attributes in every story part (mc:Fallback copies
        are not counted twice)."""
        counts = {r: 0 for r in rsid_values}
        attr = _w('rsidR')
        try:
            for part in self.parts:
                for elem in _walk(part['root']):
                    val = elem.get(attr)
                    if val and val in counts:
                        counts[val] += 1
        except Exception:
            logger.exception('Error counting rsid usage')
        return counts

    def create_rsid_rows(self, rsid_values):
        for w in self.scrollable_frame.winfo_children():
            w.destroy()
        self.rsid_rows.clear()
        self.rsid_dividers.clear()
        self.rsid_order.clear()
        self.sidebar_placeholder = None

        counts = self.rsid_counts
        active = [(r, c) for r, c in counts.items() if c > 0]

        if not active:
            tk.Label(self.scrollable_frame, text='No active rsidR values found.',
                     font=('Segoe UI', 9), bg=C['sidebar_bg'], fg=C['text_muted']).pack(pady=20)
            return

        active.sort(key=lambda x: x[1], reverse=True)
        for idx, (rsid, count) in enumerate(active):
            row = RsidRow(self.scrollable_frame, rsid, count,
                          on_pick=self.select_color, on_reset=self.reset_color, row_index=idx)
            row.pack(fill=tk.X)
            div = tk.Frame(self.scrollable_frame, bg=C['row_border'], height=1)
            div.pack(fill=tk.X)
            self.rsid_rows[rsid] = row
            self.rsid_dividers[rsid] = div
            self.rsid_order.append(rsid)
            self._bind_mousewheel_recursive(row)

        self.scrollable_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))
        self._apply_filter()

    def _apply_filter(self):
        if not self.filter_var or not self.rsid_order:
            return
        query = self.filter_var.get().strip().upper()

        # Show or hide the × button depending on whether there is text to clear
        if query:
            self.filter_clear_btn.pack(side=tk.RIGHT)
        else:
            self.filter_clear_btn.pack_forget()

        # Unpack every row and divider so we can re-pack only the matches in order
        for rsid in self.rsid_order:
            row = self.rsid_rows.get(rsid)
            div = self.rsid_dividers.get(rsid)
            if row:
                row.pack_forget()
            if div:
                div.pack_forget()

        for rsid in self.rsid_order:
            if not query or query in rsid.upper():
                row = self.rsid_rows.get(rsid)
                div = self.rsid_dividers.get(rsid)
                if row:
                    row.pack(fill=tk.X)
                if div:
                    div.pack(fill=tk.X)

        self.scrollable_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def _clear_filter(self):
        if self.filter_var:
            self.filter_var.set('')

    def select_color(self, rsid):
        color = colorchooser.askcolor(title=f'Choose colour for rsid {rsid}')
        if color[1]:
            self.rsid_colors[rsid] = color[1]
            self.auto_assigned.discard(rsid)   # a hand-picked colour always wins
            self.auto_excluded.discard(rsid)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].set_color(color[1])
            self.update_preview()
            self._update_status()

    def reset_color(self, rsid):
        """Step one level back.

        - A hand-picked colour returns to the automatic colour while
          auto-colour is on, otherwise to no colour.
        - An automatic colour is removed. Auto-colour then leaves this rsid
          uncoloured until auto-colour is turned off and on again or another
          document is opened. (Before v1.7.1, Reset re-applied the same
          automatic colour, so it appeared to do nothing.)
        """
        auto_on = self.auto_colour_var is not None and self.auto_colour_var.get()
        was_manual = rsid in self.rsid_colors and rsid not in self.auto_assigned
        self.rsid_colors.pop(rsid, None)
        self.auto_assigned.discard(rsid)
        row = self.rsid_rows.get(rsid)
        if auto_on and was_manual:
            colour = _auto_colour_for_rsid(rsid)
            self.rsid_colors[rsid] = colour
            self.auto_assigned.add(rsid)
            self.auto_excluded.discard(rsid)
            if row:
                row.set_color(colour)
        else:
            if auto_on:
                self.auto_excluded.add(rsid)
            if row:
                row.clear_color()
        self.update_preview()
        self._update_status()

    def clear_all_colors(self):
        """Remove every colour, manual and automatic, and turn auto-colour off."""
        for rsid in list(self.rsid_colors):
            self.rsid_colors.pop(rsid)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].clear_color()
        self.auto_assigned.clear()
        self.auto_excluded.clear()
        if self.auto_colour_var is not None:
            self.auto_colour_var.set(False)
        self.update_preview()
        self._update_status()

    def toggle_auto_colours(self):
        """Checkbox handler: add or remove the automatic colours."""
        if self.auto_colour_var.get():
            self._apply_auto_colours()
        else:
            self._remove_auto_colours()
        self.update_preview()
        self._update_status()

    def _apply_auto_colours(self):
        """Give each rsid that has no hand-picked colour its automatic colour.
        Applies to every rsid, including rows hidden by the filter."""
        for rsid, row in self.rsid_rows.items():
            if rsid in self.rsid_colors and rsid not in self.auto_assigned:
                continue  # keep the user's own choice
            if rsid in self.auto_excluded:
                continue  # the user reset this value while auto-colour was on
            colour = _auto_colour_for_rsid(rsid)
            self.rsid_colors[rsid] = colour
            self.auto_assigned.add(rsid)
            row.set_color(colour)

    def _remove_auto_colours(self):
        """Remove only the automatic colours; hand-picked colours stay.
        Values reset while auto-colour was on are no longer set aside, so
        turning auto-colour on again colours them too."""
        for rsid in list(self.auto_assigned):
            self.rsid_colors.pop(rsid, None)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].clear_color()
        self.auto_assigned.clear()
        self.auto_excluded.clear()

    def update_preview(self):
        if not self.parts:
            return
        try:
            text = self.preview_text
            text.config(state=tk.NORMAL)
            text.delete(1.0, tk.END)

            for rsid, color in self.rsid_colors.items():
                text.tag_configure(f'rsid_{rsid}', foreground=color, font=('Cambria', 11, 'bold'))
            text.tag_configure('default', font=('Cambria', 11), foreground='#1A1A1A')
            text.tag_configure('heading', font=('Segoe UI', 9, 'bold'), foreground=C['ribbon_bg'])
            text.tag_configure('item', font=('Segoe UI', 9, 'bold'), foreground=C['text_muted'])
            text.tag_configure('context', font=('Segoe UI', 8, 'italic'), foreground=C['text_muted'])

            last_heading = last_item = last_context = None
            for rec in self.records:
                if not rec['has_text']:
                    continue
                if rec['heading'] != last_heading:
                    gap = '\n' if last_heading is not None else ''
                    text.insert(tk.END, f'{gap}── {rec["heading"].upper()} ──\n\n', 'heading')
                    last_heading, last_item, last_context = rec['heading'], None, None
                if rec['item'] and rec['item'] != last_item:
                    text.insert(tk.END, f'{rec["item"]}\n', 'item')
                    last_item, last_context = rec['item'], None
                if rec['context'] != last_context:
                    if rec['context']:
                        text.insert(tk.END, f'[{rec["context"]}]\n', 'context')
                    last_context = rec['context']
                for segment, rsid in rec['segments']:
                    tag = f'rsid_{rsid}' if rsid and rsid in self.rsid_colors else 'default'
                    text.insert(tk.END, segment, tag)
                text.insert(tk.END, '\n\n')
            text.config(state=tk.DISABLED)
        except Exception:
            logger.exception('Error updating preview')

    def build_modified_parts(self):
        """Colour runs in every story part. Returns ({part name: new XML
        bytes} for the parts that changed, {part name: text runs coloured}).

        Preview, report and save share one rule: a run's own w:rsidR, else its
        paragraph's w:rsidR (the paragraph inside a text box, for box text).
        """
        if not self.parts:
            raise RuntimeError('No document loaded.')
        color_map = {rsid: color.lstrip('#').upper() for rsid, color in self.rsid_colors.items()}
        modified, stats = {}, {}
        if not color_map:
            return modified, stats
        with zipfile.ZipFile(self.current_file, 'r') as zf:
            for part in self.parts:
                root = _parse_xml(zf.read(part['name']))
                runs, text_runs = _colour_story_part(root, color_map)
                stats[part['name']] = text_runs
                if runs:
                    modified[part['name']] = _serialize_xml(root)
        logger.info('Coloured parts: ' + (', '.join(modified) or 'none'))
        return modified, stats

    def _common_log_header(self, log_type):
        try:
            user = getpass.getuser()
        except Exception:
            user = '(unknown)'
        return (
            '=' * 80 + '\n'
            f'{APP_NAME.upper()} — {log_type.upper()} LOG\n'
            + '=' * 80 + '\n'
            f'Log generated:        {_now_utc_iso()}\n'
            f'Tool:                {APP_NAME} v{APP_VERSION}\n'
            f'Python:              {platform.python_version()}\n'
            f'Platform:            {platform.platform()}\n'
            f'Host:                {socket.gethostname()}\n'
            f'OS user:             {user}\n'
            '\n'
        )

    def _format_file_block(self, path, hashes):
        return (
            f'File name:           {os.path.basename(path)}\n'
            f'File path:           {path}\n'
            f'File size:           {hashes["size"]:,} bytes\n'
            f'SHA-256:             {hashes["sha256"]}\n'
            f'MD5:                 {hashes["md5"]}\n'
        )

    def _format_metadata_block(self):
        c = self.source_metadata_core
        a = self.source_metadata_app
        return (
            f'Title:               {_format_value(c.get("title"))}\n'
            f'Subject:             {_format_value(c.get("subject"))}\n'
            f'Author (creator):    {_format_value(c.get("creator"))}\n'
            f'Last modified by:    {_format_value(c.get("last_modified_by"))}\n'
            f'Created:             {_format_value(c.get("created"))}\n'
            f'Last modified:       {_format_value(c.get("modified"))}\n'
            f'Revision number:     {_format_value(c.get("revision"))}\n'
            f'Keywords:            {_format_value(c.get("keywords"))}\n'
            f'Description:         {_format_value(c.get("description"))}\n'
            f'Category:            {_format_value(c.get("category"))}\n'
            f'Content status:      {_format_value(c.get("content_status"))}\n'
            f'Application:         {_format_value(a.get("Application"))}\n'
            f'App version:         {_format_value(a.get("AppVersion"))}\n'
            f'Company:             {_format_value(a.get("Company"))}\n'
            f'Manager:             {_format_value(a.get("Manager"))}\n'
            f'Template:            {_format_value(a.get("Template"))}\n'
            f'Total edit minutes:  {_format_value(a.get("TotalTime"))}\n'
            f'Pages:               {_format_value(a.get("Pages"))}\n'
            f'Words:               {_format_value(a.get("Words"))}\n'
            f'Characters:          {_format_value(a.get("Characters"))}\n'
            f'Document security:   {_format_value(a.get("DocSecurity"))}\n'
        )

    def _format_rsid_table(self):
        active = [(r, c) for r, c in self.rsid_counts.items() if c > 0]
        active.sort(key=lambda x: (-x[1], x[0]))
        total_occ = sum(c for _, c in active)
        out = [f'Unique rsidR values: {len(active)}',
               f'Total occurrences:   {total_occ}',
               '',
               f'{"RSID Value":<14}{"Occurrences":>12}',
               '-' * 26]
        for rsid, count in active:
            out.append(f'{rsid:<14}{count:>12}')
        return '\n'.join(out) + '\n'

    def _format_parts_block(self):
        counts = {}
        for rec in self.records:
            if rec['has_text']:
                counts[rec['part']] = counts.get(rec['part'], 0) + 1
        out = [f'{"Part":<28}{"Text paragraphs":>16}  Description', '-' * 78]
        for part in self.parts:
            out.append(f'{part["name"]:<28}{counts.get(part["name"], 0):>16}  {part["label"]}')
        return '\n'.join(out) + '\n'

    def _format_uncolourized_block(self):
        formatted, para_formatted, textless, no_text_sessions = self._uncolourized_edits()
        out = [
            'Edits recorded in the document that the application does not colourize.',
            'The RSID report lists each one so that a qualified examiner can manually',
            'examine the formatting applied in a different session.',
            '',
            f'Text formatted in a different session (rsidRPr):        {len(formatted)}',
            f'Paragraph formatting changed in a different session:   {len(para_formatted)}',
            f'Paragraphs without text:                               {len(textless)}',
            f'Sessions that left no visible text:                    {len(no_text_sessions)}',
        ]
        for rsid, attrs in no_text_sessions:
            where = ', '.join(f'{n} x{c}' for n, c in sorted(attrs.items())) or 'not found in any part examined'
            out.append(f'    {rsid:<12}{where}')
        return '\n'.join(out) + '\n'

    def _write_examination_log(self):
        if not self.current_file or not self.source_hashes:
            return None
        try:
            log_dir = os.path.dirname(self.current_file) or '.'
            base = os.path.splitext(os.path.basename(self.current_file))[0]
            log_path = os.path.join(log_dir, f'{base}_examination_{_now_utc_filename_stamp()}.log')

            content = (
                self._common_log_header('Examination')
                + _section('FILE UNDER EXAMINATION') + '\n'
                + self._format_file_block(self.current_file, self.source_hashes)
                + '\n'
                + _section('DOCUMENT METADATA') + '\n'
                + self._format_metadata_block()
                + '\n'
                + _section('STORY PARTS EXAMINED') + '\n'
                + self._format_parts_block()
                + '\n'
                + _section('rsidR VALUES DISCOVERED IN DOCUMENT') + '\n'
                + self._format_rsid_table()
                + '\n'
                + _section('EDITS NOT COLOURIZED') + '\n'
                + self._format_uncolourized_block()
                + '\n'
                + '=' * 80 + '\n'
                + 'End of examination log.\n'
            )

            with open(log_path, 'w', encoding='utf-8') as f:
                f.write(content)
            logger.info(f'Examination log written: {log_path}')
            return log_path
        except Exception as exc:
            logger.exception('Failed to write examination log')
            messagebox.showwarning('Log Warning', f'Document opened, but examination log could not be written:\n{exc}')
            return None

    def _write_colourization_log(self, output_path, output_hashes):
        try:
            log_dir = os.path.dirname(output_path) or '.'
            base = os.path.splitext(os.path.basename(output_path))[0]
            log_path = os.path.join(log_dir, f'{base}_colourization_{_now_utc_filename_stamp()}.log')

            if self.rsid_colors:
                rows = [f'{"RSID Value":<14}{"Occurrences":>12}  {"Colour (hex)":<14}{"RGB":<18}{"Assigned":<8}']
                rows.append('-' * 68)
                items = sorted(self.rsid_colors.items(), key=lambda kv: -self.rsid_counts.get(kv[0], 0))
                for rsid, hex_c in items:
                    occ = self.rsid_counts.get(rsid, 0)
                    source = 'Auto' if rsid in self.auto_assigned else 'Manual'
                    rows.append(f'{rsid:<14}{occ:>12}  {hex_c.upper():<14}{_hex_to_rgb_triple(hex_c):<18}{source:<8}')
                rows.append('')
                rows.append(f'{"Part":<28}{"Text runs coloured":>20}')
                rows.append('-' * 48)
                for part in self.parts:
                    rows.append(f'{part["name"]:<28}{self.last_save_stats.get(part["name"], 0):>20}')
                colour_block = '\n'.join(rows) + '\n'
                total_coloured = sum(self.rsid_counts.get(r, 0) for r in self.rsid_colors)
                auto_on = bool(self.auto_colour_var is not None and self.auto_colour_var.get())
                text_runs = sum(self.last_save_stats.values())
                summary = (f'rsidR values coloured: {len(self.rsid_colors)} of {len(self.rsid_counts)} discovered\n'
                           f'Occurrences:           {total_coloured} (w:rsidR attributes holding the coloured values)\n'
                           f'Text runs coloured:    {text_runs} (runs with visible text changed in the saved file)\n'
                           f'Auto-colour:           {"On" if auto_on else "Off"}'
                           f' ({len(self.auto_assigned)} automatic, '
                           f'{len(self.rsid_colors) - len(self.auto_assigned)} manual)\n'
                           f'Auto-colour method:    {AUTO_COLOUR_METHOD}\n\n')
            else:
                colour_block = '(No rsidR values were assigned a colour.)\n'
                summary = ''

            content = (
                self._common_log_header('Colourization')
                + _section('ORIGINAL (SOURCE) FILE') + '\n'
                + self._format_file_block(self.current_file, self.source_hashes)
                + '\n'
                + _section('COLOURIZED (OUTPUT) FILE') + '\n'
                + self._format_file_block(output_path, output_hashes)
                + '\n'
                + _section('ORIGINAL DOCUMENT METADATA') + '\n'
                + self._format_metadata_block()
                + '\n'
                + _section('COLOUR ASSIGNMENTS') + '\n'
                + summary
                + colour_block
                + '\n'
                + '=' * 80 + '\n'
                + 'End of colourization log.\n'
            )

            with open(log_path, 'w', encoding='utf-8') as f:
                f.write(content)
            logger.info(f'Colourization log written: {log_path}')
            return log_path
        except Exception as exc:
            logger.exception('Failed to write colourization log')
            messagebox.showwarning('Log Warning', f'Document saved, but colourization log could not be written:\n{exc}')
            return None

    def _update_status(self):
        total = len(self.rsid_rows)
        coloured = len(self.rsid_colors)
        if total:
            auto = len(self.auto_assigned)
            auto_note = f'  ({auto} automatic, {coloured - auto} manual)' if auto else ''
            self.status_var.set(f'  {coloured} of {total} rsidR value{"s" if total != 1 else ""} '
                                f'assigned a colour{auto_note}')
        else:
            self.status_var.set('  No document loaded')

    def _cleanup_temp(self):
        if self.temp_dir:
            shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = None
        self._cached_page_map = {}

    def __del__(self):
        self._cleanup_temp()

# ---------------------------------------------------------------------------
def main():
    root = tk.Tk()
    try:
        root.tk.call('tk', 'scaling', 1.25)
    except Exception:
        pass
    app = WordRsidColorizer(root)
    root.mainloop()

if __name__ == '__main__':
    main()