#!/usr/bin/env python3
"""
Mass PowerPoint Presentation Generator
Automates generation of Catholic Mass PowerPoint presentations from a template,
a setup CSV, markdown hymn files, and online liturgical information.
"""

import os
import sys
import re
import copy
import argparse
import datetime
import json
import urllib.request
from bs4 import BeautifulSoup
from PIL import Image

from pptx import Presentation
from pptx.parts.presentation import PresentationPart
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Ensure new slide XML parts receive unique partnames even if slides were deleted
PresentationPart._next_slide_partname = property(
    lambda self: self.package.next_partname('/ppt/slides/slide%d.xml')
)


# Mapping of the template slides based on ppt_structure.md
TEMPLATE_SECTIONS = [
    ('title_slide', [0]),
    ('welcome_message', [1]),
    ('divider', [2]),
    ('entrance_hymn', [3, 4, 5]),
    ('divider', [6]),
    ('confessio', [7, 8]),
    ('divider', [9]),
    ('kyrie_eleison', [10]),
    ('divider', [11]),
    ('gloria', [12, 13, 14, 15]),
    ('divider', [16]),
    ('response', [17]),
    ('divider', [18]),
    ('credo', [19, 20, 21, 22, 23, 24, 25]),
    ('divider', [26]),
    ('offertory_1', [27, 28, 29]),
    ('divider', [30]),
    ('offertory_2', [31, 32, 33]),
    ('divider', [34]),
    ('offertory_3', [35, 36, 37]),
    ('divider', [38]),
    ('sanctus', [39, 40]),
    ('divider', [41]),
    ('mysterium_fideii', [42]),
    ('divider', [43]),
    ('agnus_dei', [44, 45]),
    ('divider', [46]),
    ('communion_1', [47, 48, 49]),
    ('divider', [50]),
    ('communion_2', [51, 52, 53]),
    ('divider', [54]),
    ('prayer_to_st_michael', [55, 56]),
    ('divider', [57]),
    ('recessional_hymn', [58, 59, 60]),
    ('divider', [61]),
]

OPTIONAL_HYMN_SECTIONS = {
    'offertory_1': 16, # index in TEMPLATE_SECTIONS
    'offertory_2': 18,
    'offertory_3': 20,
    'communion_1': 28,
    'communion_2': 30,
}

KEY_MAP = {
    'entrance': 'entrance_hymn',
    'entrance_hymn': 'entrance_hymn',
    'offertory_1': 'offertory_1',
    'offertory_2': 'offertory_2',
    'offertory_3': 'offertory_3',
    'communion_1': 'communion_1',
    'communion_2': 'communion_2',
    'recessional': 'recessional_hymn',
    'recessional_hymn': 'recessional_hymn',
}


def get_upcoming_sunday(dt=None):
    """Returns date of upcoming Sunday. If dt is already Sunday, returns dt."""
    if dt is None:
        dt = datetime.date.today()
    days_ahead = (6 - dt.weekday()) % 7
    return dt + datetime.timedelta(days=days_ahead)


def get_liturgical_cycle_letter(target_date):
    """Calculates liturgical cycle (Year A, B, or C) for a given date."""
    year = target_date.year
    # Find 1st Sunday of Advent (Sunday between Nov 27 and Dec 3)
    advent_1 = None
    for d in range(27, 31):
        dt = datetime.date(year, 11, d)
        if dt.weekday() == 6:
            advent_1 = dt
            break
    if not advent_1:
        for d in range(1, 4):
            dt = datetime.date(year, 12, d)
            if dt.weekday() == 6:
                advent_1 = dt
                break
    cycle_year = year + 1 if (advent_1 and target_date >= advent_1) else year
    cycles = {1: 'A', 2: 'B', 0: 'C'}
    return cycles[cycle_year % 3]


def get_advent_week(title_text, target_date=None):
    """
    Returns the Advent week number (1..4) if and only if the celebration is in Advent,
    otherwise returns None.
    """
    nm = (title_text or '').strip().lower()
    ord_map = {
        'first': 1, '1st': 1, '1': 1,
        'second': 2, '2nd': 2, '2': 2,
        'third': 3, '3rd': 3, '3': 3,
        'fourth': 4, '4th': 4, '4': 4,
    }

    if nm:
        m = (
            re.search(r'\b(first|second|third|fourth|1st|2nd|3rd|4th|[1-4])\s+sun(?:day)?\s+(?:of|in)\s+advent\b', nm)
            or re.search(r'\badvent\s*(?:week\s*)?(first|second|third|fourth|1st|2nd|3rd|4th|[1-4])\b', nm)
            or re.search(r'\b(first|second|third|fourth|1st|2nd|3rd|4th|[1-4])\s+week\s+of\s+advent\b', nm)
        )
        if m:
            return ord_map.get(m.group(1))
        if 'gaudete' in nm:
            return 3
        if 'advent' not in nm:
            return None

    # Fallback to liturgical date calculation only when title is empty or mentions Advent without a week number
    if target_date is not None:
        year = target_date.year
        advent_1 = None
        for d in range(27, 31):
            dt = datetime.date(year, 11, d)
            if dt.weekday() == 6:
                advent_1 = dt
                break
        if not advent_1:
            for d in range(1, 4):
                dt = datetime.date(year, 12, d)
                if dt.weekday() == 6:
                    advent_1 = dt
                    break
        if advent_1 and advent_1 <= target_date <= datetime.date(year, 12, 24):
            week = (target_date - advent_1).days // 7 + 1
            if 1 <= week <= 4:
                return week
    return None


def _compute_easter_sunday(year):
    """Anonymous Gregorian computus for Easter Sunday."""
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = ((h + l - 7 * m + 114) % 31) + 1
    return datetime.date(year, month, day)


def apply_sacbc_sunday_transfers(target_date, title, event_key=''):
    """
    Applies SACBC (Southern Africa) Sunday transfers on top of the General Roman Calendar:
      - Epiphany: Sunday between January 2 and January 8 (instead of January 6)
      - Ascension: 7th Sunday of Easter (Easter + 42 days, instead of Thursday)
      - Corpus Christi: Sunday after Trinity Sunday (Easter + 63 days, instead of Thursday)
    """
    if target_date.weekday() != 6:  # Sunday only
        return title, event_key

    if target_date.month == 1 and 2 <= target_date.day <= 8:
        return "The Epiphany of the Lord", "Epiphany"

    easter = _compute_easter_sunday(target_date.year)
    days_after_easter = (target_date - easter).days
    if days_after_easter == 42:
        return "The Ascension of the Lord", "Ascension"
    if days_after_easter == 63:
        return "The Most Holy Body and Blood of Christ (Corpus Christi)", "CorpusChristi"

    return title, event_key


def resolve_lectionary_psalm_response(title, target_date=None, event_key=''):
    """
    Looks up the Responsorial Psalm refrain text from webapp/psalms.json.
    Matches the exact dataset and resolution logic used by the webapp.
    """
    json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'webapp', 'psalms.json')
    if not os.path.exists(json_path):
        json_path = 'webapp/psalms.json'
    if not os.path.exists(json_path):
        return None

    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            ps = json.load(f)
    except Exception:
        return None

    y = get_liturgical_cycle_letter(target_date) if target_date else 'A'
    ev_k = (event_key or '').lower()
    nm = (title or '').lower()

    # 1. Ordinary Sunday
    m = re.search(r'ordsunday(\d+)', ev_k) or re.search(r'(\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+(?:in|of)\s+ord(?:inary)?\s+time', nm)
    if m:
        w = str(int(m.group(1)))
        return ps.get('ordinary', {}).get(y, {}).get(w)

    # 2. Christ the King (34th Sunday in Ordinary Time)
    if 'christking' in ev_k or 'christ the king' in nm or 'king of the universe' in nm:
        return ps.get('ordinary', {}).get(y, {}).get('34')

    # 3. Trinity
    if 'trinity' in ev_k or 'trinity' in nm:
        return ps.get('solemnities', {}).get('trinity', {}).get(y)

    # 4. Corpus Christi
    if 'corpuschristi' in ev_k or 'corpus christi' in nm or 'body and blood' in nm:
        return ps.get('solemnities', {}).get('corpus_christi', {}).get(y)

    # 5. Holy Family
    if 'holyfamily' in ev_k or 'holy family' in nm:
        return ps.get('solemnities', {}).get('holy_family', {}).get(y)

    # 6. Advent
    m = re.search(r'advent(\d)', ev_k) or re.search(r'(first|second|third|fourth|1st|2nd|3rd|4th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+of\s+advent', nm)
    if m:
        wMap = {'first': '1', '1st': '1', 'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return ps.get('advent', {}).get(y, {}).get(w)

    # 7. Lent
    if 'palmsun' in ev_k or 'palm sunday' in nm or 'palm sun' in nm:
        return ps.get('lent', {}).get(y, {}).get('palm')
    m = re.search(r'lent(\d)', ev_k) or re.search(r'(first|second|third|fourth|fifth|1st|2nd|3rd|4th|5th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+of\s+lent', nm)
    if m:
        wMap = {'first': '1', '1st': '1', 'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4', 'fifth': '5', '5th': '5'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return ps.get('lent', {}).get(y, {}).get(w)

    # 8. Easter
    if ev_k == 'easter' or 'easter sunday' in nm or 'easter sun' in nm or nm == 'easter':
        return ps.get('easter', {}).get(y, {}).get('1')
    if 'ascension' in ev_k or 'ascension' in nm:
        return ps.get('easter', {}).get(y, {}).get('ascension')
    if 'pentecost' in ev_k or 'pentecost' in nm:
        return ps.get('easter', {}).get(y, {}).get('pentecost')
    m = re.search(r'easter(\d)', ev_k) or re.search(r'(second|third|fourth|fifth|sixth|seventh|2nd|3rd|4th|5th|6th|7th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+of\s+easter', nm)
    if m:
        wMap = {'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4', 'fifth': '5', '5th': '5', 'sixth': '6', '6th': '6', 'seventh': '7', '7th': '7'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return ps.get('easter', {}).get(y, {}).get(w)

    # Solemnities and feasts
    if 'christmas2' in ev_k or 'second sunday after christmas' in nm or '2nd sunday after christmas' in nm or 'second sunday of christmas' in nm or '2nd sunday of christmas' in nm:
        return ps.get('solemnities', {}).get('christmas2')
    if 'christmasoctave7' in ev_k or '7th day of the octave of christmas' in nm or 'seventh day in the octave of christmas' in nm or 'seventh day within the octave of christmas' in nm or 'december 31' in nm:
        return ps.get('solemnities', {}).get('christmas_octave_7')
    if 'marymotherofgod' in ev_k or 'mother of god' in nm:
        return ps.get('solemnities', {}).get('mary_mother_of_god')
    for s_key in ['epiphany', 'baptism', 'all_saints']:
        if s_key in ev_k or s_key.replace('_', ' ') in nm or s_key in nm:
            return ps.get('solemnities', {}).get(s_key)
    if 'christmas' in ev_k or 'christmas' in nm or 'nativity of the lord' in nm:
        return ps.get('solemnities', {}).get('christmas')

    return None


def resolve_lectionary_theme(title, target_date=None, event_key=''):
    """
    Looks up the Sunday liturgical theme, Scripture readings, and theme tags
    from webapp/lectionary.json (shared with the webapp recommendation engine).
    """
    json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'webapp', 'lectionary.json')
    if not os.path.exists(json_path):
        json_path = 'webapp/lectionary.json'
    if not os.path.exists(json_path):
        return None

    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            lec = json.load(f)
    except Exception:
        return None

    y = get_liturgical_cycle_letter(target_date) if target_date else 'A'
    ev_k = (event_key or '').lower()
    nm = (title or '').lower()

    # 1. Ordinary Sunday
    m = re.search(r'ordsunday(\d+)', ev_k) or re.search(r'(\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+(?:in|of)\s+ord(?:inary)?\s+time', nm)
    if m:
        w = str(int(m.group(1)))
        return lec.get('ordinary', {}).get(y, {}).get(w)

    # 2. Christ the King
    if 'christking' in ev_k or 'christ the king' in nm or 'king of the universe' in nm:
        return lec.get('ordinary', {}).get(y, {}).get('34')

    # 3. Cycle-specific solemnities
    if 'trinity' in ev_k or 'trinity' in nm:
        return lec.get('solemnities', {}).get('trinity', {}).get(y)
    if 'corpuschristi' in ev_k or 'corpus christi' in nm or 'body and blood' in nm:
        return lec.get('solemnities', {}).get('corpus_christi', {}).get(y)
    if 'holyfamily' in ev_k or 'holy family' in nm:
        return lec.get('solemnities', {}).get('holy_family', {}).get(y)

    # 4. Advent
    m = re.search(r'advent(\d)', ev_k) or re.search(r'(first|second|third|fourth|1st|2nd|3rd|4th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+(?:of|in)\s+advent', nm)
    if m:
        wMap = {'first': '1', '1st': '1', 'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return lec.get('advent', {}).get(y, {}).get(w)

    # 5. Lent & Palm Sunday
    if 'palmsun' in ev_k or 'palm sunday' in nm or 'palm sun' in nm:
        return lec.get('lent', {}).get(y, {}).get('palm')
    m = re.search(r'lent(\d)', ev_k) or re.search(r'(first|second|third|fourth|fifth|1st|2nd|3rd|4th|5th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+(?:of|in)\s+lent', nm)
    if m:
        wMap = {'first': '1', '1st': '1', 'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4', 'fifth': '5', '5th': '5'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return lec.get('lent', {}).get(y, {}).get(w)

    # 6. Easter, Ascension & Pentecost
    if ev_k == 'easter' or 'easter sunday' in nm or 'easter sun' in nm or nm == 'easter':
        return lec.get('easter', {}).get(y, {}).get('1')
    if 'ascension' in ev_k or 'ascension' in nm:
        return lec.get('easter', {}).get(y, {}).get('ascension')
    if 'pentecost' in ev_k or 'pentecost' in nm:
        return lec.get('easter', {}).get(y, {}).get('pentecost')
    m = re.search(r'easter(\d)', ev_k) or re.search(r'(second|third|fourth|fifth|sixth|seventh|2nd|3rd|4th|5th|6th|7th|\d+)(?:st|nd|rd|th)?\s+sun(?:day)?\s+(?:of|in)\s+easter', nm)
    if m:
        wMap = {'second': '2', '2nd': '2', 'third': '3', '3rd': '3', 'fourth': '4', '4th': '4', 'fifth': '5', '5th': '5', 'sixth': '6', '6th': '6', 'seventh': '7', '7th': '7'}
        w = wMap.get(m.group(1).lower(), m.group(1))
        return lec.get('easter', {}).get(y, {}).get(w)

    # 7. Solemnities & major feasts
    sol = lec.get('solemnities', {})
    if 'christmas2' in ev_k or 'second sunday after christmas' in nm or '2nd sunday after christmas' in nm:
        return sol.get('christmas2')
    if 'christmas' in ev_k or 'christmas' in nm or 'nativity of the lord' in nm:
        return sol.get('christmas')
    if 'marymotherofgod' in ev_k or 'mother of god' in nm:
        return sol.get('mary_mother_of_god')
    if 'epiphany' in ev_k or 'epiphany' in nm:
        return sol.get('epiphany')
    if 'baptism' in ev_k or 'baptism of the lord' in nm:
        return lec.get('ordinary', {}).get(y, {}).get('1') or sol.get('baptism')
    for s_key in ['presentation', 'sacred_heart', 'transfiguration', 'assumption', 'all_saints', 'immaculate_conception']:
        if s_key.replace('_', '') in ev_k or s_key.replace('_', ' ') in nm:
            return sol.get(s_key)

    return None


def fetch_liturgical_info(target_date):
    """
    Fetches the Catholic liturgical title and Responsorial Psalm response
    for target_date (Roman Rite).
    Uses the shared lectionary dataset first, and falls back to CatholicReadings.org.
    """
    year, month, day = target_date.year, target_date.month, target_date.day
    title = None
    event_key = ''
    response_text = None

    # 1. Fetch celebration title (try LitCal first to match webapp, then Calapi)
    litcal_year = year + 1 if (month == 12 or (month == 11 and day >= 27)) else year
    years_to_try = [litcal_year]
    if litcal_year != year:
        years_to_try.append(year)
    for ly in years_to_try:
        litcal_url = f"https://litcal.johnromanodorazio.com/api/v5/calendar?year={ly}&locale=en"
        try:
            req = urllib.request.Request(litcal_url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=4) as resp:
                data = json.loads(resp.read().decode())
                events = data.get('litcal', [])
                date_prefix = f"{year}-{month:02d}-{day:02d}"
                day_events = [e for e in events if e.get('date', '').startswith(date_prefix)]
                ev = next((e for e in day_events if not e.get('event_key', '').endswith('_vigil')), None) or (day_events[0] if day_events else None)
                if ev:
                    title = ev.get('name')
                    event_key = ev.get('event_key', '')
                    break
        except Exception:
            pass

    if not title:
        cal_url = f"http://calapi.inadiutorium.cz/api/v0/en/calendars/default/{year}/{month:02d}/{day:02d}"
        try:
            req = urllib.request.Request(cal_url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=4) as resp:
                data = json.loads(resp.read().decode())
                if data.get('celebrations'):
                    title = data['celebrations'][0].get('title')
        except Exception as e:
            print(f"[Warning] Failed to fetch calendar from calapi: {e}")

    # Fallback title if None
    if not title:
        advent_1 = None
        for d in range(27, 31):
            dt = datetime.date(year, 11, d)
            if dt.weekday() == 6:
                advent_1 = dt
                break
        if not advent_1:
            for d in range(1, 4):
                dt = datetime.date(year, 12, d)
                if dt.weekday() == 6:
                    advent_1 = dt
                    break
        if advent_1 and target_date >= advent_1 and (month == 11 or (month == 12 and day <= 24)):
            diff_weeks = (target_date - advent_1).days // 7 + 1
            names = ["1st Sunday of Advent", "2nd Sunday of Advent", "3rd Sunday of Advent", "4th Sunday of Advent"]
            title = names[diff_weeks - 1] if 1 <= diff_weeks <= 4 else "Sunday of Advent"
            event_key = f"Advent{diff_weeks}"
        else:
            title = "Sunday in Ordinary Time"

    # 1b. Apply Southern African (SACBC) Sunday Solemnity transfers
    # (LitCal returns the General Roman Calendar; no national 'ZA' calendar is provided.)
    title, event_key = apply_sacbc_sunday_transfers(target_date, title, event_key)

    # 2. Responsorial Psalm Refrain from shared lectionary database (webapp/psalms.json)
    response_text = resolve_lectionary_psalm_response(title, target_date, event_key)

    # 3. If not in local dataset, fall back to online CatholicReadings.org scrape
    if not response_text:
        ord_map = [
            (r'\b33rd\b', 'thirty-third'), (r'\b32nd\b', 'thirty-second'), (r'\b31st\b', 'thirty-first'),
            (r'\b30th\b', 'thirtieth'), (r'\b29th\b', 'twenty-ninth'), (r'\b28th\b', 'twenty-eighth'),
            (r'\b27th\b', 'twenty-seventh'), (r'\b26th\b', 'twenty-sixth'), (r'\b25th\b', 'twenty-fifth'),
            (r'\b24th\b', 'twenty-fourth'), (r'\b23rd\b', 'twenty-third'), (r'\b22nd\b', 'twenty-second'),
            (r'\b21st\b', 'twenty-first'), (r'\b20th\b', 'twentieth'), (r'\b19th\b', 'nineteenth'),
            (r'\b18th\b', 'eighteenth'), (r'\b17th\b', 'seventeenth'), (r'\b16th\b', 'sixteenth'),
            (r'\b15th\b', 'fifteenth'), (r'\b14th\b', 'fourteenth'), (r'\b13th\b', 'thirteenth'),
            (r'\b12th\b', 'twelfth'), (r'\b11th\b', 'eleventh'), (r'\b10th\b', 'tenth'),
            (r'\b9th\b', 'ninth'), (r'\b8th\b', 'eighth'), (r'\b7th\b', 'seventh'),
            (r'\b6th\b', 'sixth'), (r'\b5th\b', 'fifth'), (r'\b4th\b', 'fourth'),
            (r'\b3rd\b', 'third'), (r'\b2nd\b', 'second'), (r'\b1st\b', 'first')
        ]
        clean_title = title.lower()
        for pat, word in ord_map:
            clean_title = re.sub(pat, word, clean_title)
        slug = re.sub(r'[^a-z0-9]+', '-', clean_title).strip('-')

        slug_candidates = [
            f"{slug}-year-a",
            f"{slug}-year-b",
            f"{slug}-year-c",
            slug
        ]

        import gzip
        for sc in slug_candidates:
            url = f"https://catholicreadings.org/{sc}/"
            try:
                req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'})
                with urllib.request.urlopen(req, timeout=6) as resp:
                    raw_bytes = resp.read()
                    if raw_bytes[:2] == b'\x1f\x8b':
                        raw_bytes = gzip.decompress(raw_bytes)
                    soup = BeautifulSoup(raw_bytes.decode('utf-8', errors='ignore'), 'html.parser')
                    for tag in soup.find_all(['strong', 'p']):
                        t = tag.get_text().strip()
                        if t.startswith('R.') or t.startswith('R '):
                            cleaned = re.sub(r'^R\.?\s*(?:\([^)]*\))?\s*', '', t).strip()
                            first_line = cleaned.splitlines()[0].strip()
                            if len(first_line) > 5:
                                response_text = first_line
                                break
                    if response_text:
                        break
            except Exception:
                pass

    return title, response_text


def format_psalm_response(text):
    """Formats psalm response text into balanced uppercase lines for slide display."""
    text = text.strip().rstrip('.').upper()
    words = text.split()
    if len(text) <= 28 or len(words) <= 3:
        return [text]

    # Split into balanced lines
    mid = len(words) // 2
    # Adjust split point to avoid orphan prepositions if possible
    if mid > 1 and words[mid] in ['IN', 'OF', 'TO', 'AND', 'FOR', 'ON', 'WITH']:
        pass
    line1 = " ".join(words[:mid])
    line2 = " ".join(words[mid:])
    return [line1, line2]


def parse_setup_csv(csv_path_or_text):
    """
    Parses mass_setup.csv (or pasted WhatsApp text message) into a dictionary of {section_name: hymn_name}.
    Ignores mass;mass_of_renew or empty entries.
    Supports arbitrary numbers of offertory and communion hymns.
    """
    hymns = {}
    if os.path.isfile(csv_path_or_text):
        with open(csv_path_or_text, 'r', encoding='utf-8') as f:
            lines = f.readlines()
    else:
        lines = csv_path_or_text.splitlines()

    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'):
            continue

        # Split on the first delimiter (; : or ,)
        if ';' in line:
            raw_key, raw_val = line.split(';', 1)
        elif ':' in line and not line.lower().startswith('http'):
            raw_key, raw_val = line.split(':', 1)
        elif ',' in line:
            raw_key, raw_val = line.split(',', 1)
        else:
            continue

        key = raw_key.strip().lower()
        val = raw_val.strip()

        if key == 'date':
            hymns['date'] = val
            continue
        if key == 'mass':
            hymns['mass_setting'] = val
            continue
        if key in ('response', 'psalm', 'psalm_response'):
            hymns['response'] = val
            continue
        if key in ('title', 'celebration', 'celebration_title'):
            hymns['celebration_title'] = val
            continue

        parts = [p.strip() for p in re.split(r'[;,]', raw_val) if p.strip()]
        if not parts:
            continue

        if key in ('entrance', 'entrance_hymn'):
            hymns['entrance_hymn'] = parts[0]
        elif key in ('recessional', 'recessional_hymn'):
            hymns['recessional_hymn'] = parts[0]
        elif key == 'offertory':
            if len(parts) > 1:
                for i, p in enumerate(parts, start=1):
                    hymns[f'offertory_{i}'] = p
            else:
                hymns['offertory_1'] = parts[0]
        elif key == 'communion':
            if len(parts) > 1:
                for i, p in enumerate(parts, start=1):
                    hymns[f'communion_{i}'] = p
            else:
                hymns['communion_1'] = parts[0]
        elif re.match(r'^offertory_\d+$', key):
            hymns[key] = parts[0]
        elif re.match(r'^communion_\d+$', key):
            hymns[key] = parts[0]
        elif key in KEY_MAP:
            hymns[KEY_MAP[key]] = parts[0]
    return hymns


def resolve_hymn_file(hymn_name, assets_dir='assets'):
    """Finds the markdown file for a given hymn name in assets/ or subfolders."""
    name = hymn_name.strip()
    if not name.endswith('.md'):
        name += '.md'

    direct = os.path.join(assets_dir, name)
    if os.path.exists(direct):
        return direct

    for root, dirs, files in os.walk(assets_dir):
        for f in files:
            if f.lower() == name.lower():
                return os.path.join(root, f)

    return None


def parse_hymn_markdown(filepath):
    """
    Parses a hymn markdown file into sections (verses) and author.
    Sections are separated by '---'.
    """
    with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()

    raw_sections = re.split(r'\n\s*---\s*\n', content)
    sections = []
    author = None

    for s in raw_sections:
        s = s.strip()
        if not s:
            continue

        # Extract author from <span ...>-Author</span> (supports multiple spans)
        spans = re.findall(r'<span[^>]*>(.*?)</span>', s, flags=re.IGNORECASE | re.DOTALL)
        if spans:
            author_lines = []
            for sp in spans:
                auth_raw = sp.strip()
                if auth_raw.startswith('-'):
                    auth_raw = auth_raw[1:].strip()
                if auth_raw:
                    author_lines.append(auth_raw)
            if author_lines:
                author = author_lines
            s = re.sub(r'<span[^>]*>.*?</span>', '', s, flags=re.IGNORECASE | re.DOTALL)

        # Remove markdown image links
        s = re.sub(r'!\[.*?\]\(.*?\)', '', s)

        # Strip leading/trailing spaces and tabs on each line, ignoring markdown titles/headings starting with '#'
        raw_lines = []
        for line in s.splitlines():
            cleaned = line.replace('\t', '').strip(' \t\r\n\xa0')
            if cleaned.startswith('#'):
                continue
            raw_lines.append(cleaned)

        # Trim leading and trailing empty lines from the section
        while raw_lines and not raw_lines[0]:
            raw_lines.pop(0)
        while raw_lines and not raw_lines[-1]:
            raw_lines.pop()

        if raw_lines:
            sections.append(raw_lines)

    return sections, author


def get_template_font_size(shape, default_pt=36):
    """Inspects shape for template body font size (default 36pt), ignoring whitespace-only runs."""
    if not shape or not shape.has_text_frame:
        return Pt(default_pt)
    for p in shape.text_frame.paragraphs:
        if not p.text.strip():
            continue
        if p.font and p.font.size and p.font.size.pt >= 20:
            return p.font.size
        for r in p.runs:
            if r.text.strip() and r.font and r.font.size and r.font.size.pt >= 20:
                return r.font.size
    try:
        import xml.etree.ElementTree as ET
        A_NS = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        root = ET.fromstring(shape._element.txBody.xml)
        # Prefer list style default body font size before scanning stray runs
        for elem in root.findall(f'.//{A_NS}lstStyle/{A_NS}lvl1pPr/{A_NS}defRPr'):
            sz = elem.attrib.get('sz')
            if sz and int(sz) >= 2000:
                return Pt(int(sz) / 100)
        for run in root.findall(f'.//{A_NS}r'):
            t_elem = run.find(f'{A_NS}t')
            if t_elem is None or not (t_elem.text and t_elem.text.strip()):
                continue
            rPr = run.find(f'{A_NS}rPr')
            if rPr is not None:
                sz = rPr.attrib.get('sz')
                if sz and int(sz) >= 2000:
                    return Pt(int(sz) / 100)
        for elem in root.findall(f'.//{A_NS}defRPr'):
            sz = elem.attrib.get('sz')
            if sz and int(sz) >= 2000:
                return Pt(int(sz) / 100)
    except Exception:
        pass
    return Pt(default_pt)


_ARIAL_FONT_CACHE = {}


def _load_arial_bold_font(size_pt):
    """Loads Arial Bold or metric-equivalent Liberation Sans Bold for accurate text measurement."""
    from PIL import ImageFont
    px = max(1, int(round(size_pt)))
    if px in _ARIAL_FONT_CACHE:
        return _ARIAL_FONT_CACHE[px]
    candidates = [
        '/usr/share/fonts/liberation/LiberationSans-Bold.ttf',
        '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
        '/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf',
        '/Library/Fonts/Arial Bold.ttf',
        'C:/Windows/Fonts/arialbd.ttf',
        '/usr/share/fonts/TTF/DejaVuSans-Bold.ttf',
    ]
    font = None
    for path in candidates:
        if os.path.exists(path):
            try:
                font = ImageFont.truetype(path, px)
                break
            except Exception:
                pass
    _ARIAL_FONT_CACHE[px] = font
    return font


def _count_wrapped_lines(text, size_pt, max_w_pt):
    """Estimates how many visual lines `text` wraps into at `size_pt` Arial Bold in `max_w_pt`."""
    if not text or not text.strip():
        return 1
    font = _load_arial_bold_font(size_pt)
    if font is not None:
        words = text.split(' ')
        lines = 1
        cur = ''
        for w in words:
            test = f'{cur} {w}'.strip() if cur else w
            if font.getlength(test) <= max_w_pt or not cur:
                cur = test
            else:
                lines += 1
                cur = w
        return lines
    # Conservative fallback if no TTF font is installed
    avg_char_pt = size_pt * (0.70 if text.isupper() else 0.56)
    chars_per_line = max(1, int(max_w_pt / avg_char_pt))
    words = text.split(' ')
    lines = 1
    cur_len = 0
    for w in words:
        add = len(w) if cur_len == 0 else len(w) + 1
        if cur_len == 0 or cur_len + add <= chars_per_line:
            cur_len += add
        else:
            lines += 1
            cur_len = len(w)
    return lines


def estimate_text_frame_bottom_in(shape, default_pt=36.0):
    """
    Conservatively estimates the bottom Y position (in inches) of rendered text
    inside `shape` so we can guarantee clearance above the end-of-hymn banner.
    """
    tf = shape.text_frame
    l_ins_pt = (tf.margin_left if tf.margin_left is not None else 91440) / 12700.0
    r_ins_pt = (tf.margin_right if tf.margin_right is not None else 91440) / 12700.0
    t_ins_pt = (tf.margin_top if tf.margin_top is not None else 45720) / 12700.0
    max_w_pt = max(72.0, (shape.width / 12700.0) - l_ins_pt - r_ins_pt)

    y_pt = (shape.top / 12700.0) + t_ins_pt
    for pi, p in enumerate(tf.paragraphs):
        sz_pt = default_pt
        if p.font and p.font.size:
            sz_pt = p.font.size.pt
        elif p.runs and p.runs[0].font and p.runs[0].font.size:
            sz_pt = p.runs[0].font.size.pt
        sb_pt = (p.space_before / 12700.0) if p.space_before else 0.0
        sa_pt = (p.space_after / 12700.0) if p.space_after else 0.0
        ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.0
        if pi > 0:
            y_pt += sb_pt
        n_lines = _count_wrapped_lines(p.text, sz_pt, max_w_pt)
        # 1.22x gives a slight safety margin over PowerPoint's ~1.18-1.20x Arial single-line height
        y_pt += n_lines * (sz_pt * 1.22 * ls) + sa_pt
    return y_pt / 72.0


def _send_shape_behind(pic_shape, text_shape):
    """Places pic_shape behind text_shape in the slide spTree z-order."""
    spTree = pic_shape._element.getparent()
    if spTree is not None and text_shape._element.getparent() is spTree:
        children = list(spTree)
        pic_idx = children.index(pic_shape._element)
        txt_idx = children.index(text_shape._element)
        if pic_idx > txt_idx:
            spTree.remove(pic_shape._element)
            spTree.insert(txt_idx, pic_shape._element)


DEFAULT_TEMPLATE_PATH = "mass_template_16x9.pptx"
DEFAULT_BODY_FONT_PT = 36

# Legacy end-of-hymn cross height reference (_hymn_end.jpg, 154x195)
CROSS_DEFAULT_W_EMU = 1219200   # ~1.333"
CROSS_DEFAULT_H_EMU = 1544637   # ~1.689"
CROSS_DEFAULT_BOTTOM_IN = 7.30

# New end-of-hymn banner (_hymn_end_banner.png, 1024x256, 4:1 aspect ratio):
# Half the height of the previous cross (~0.845"), bottom aligned to the same Y (7.30").
HYMN_END_BANNER_REL_PATH = os.path.join("assets", "_assets", "_hymn_end_banner.png")
HYMN_END_LEGACY_REL_PATH = os.path.join("assets", "_assets", "_hymn_end.jpg")
HYMN_END_DEFAULT_H_EMU = CROSS_DEFAULT_H_EMU // 2   # 772318 EMU (~0.845")
HYMN_END_DEFAULT_W_EMU = HYMN_END_DEFAULT_H_EMU * 4 # 3089272 EMU (~3.378", 4:1 ratio)
HYMN_END_DEFAULT_BOTTOM_IN = CROSS_DEFAULT_BOTTOM_IN

SLIDE_WIDTH_EMU = 12192000      # 13.333" (16:9 widescreen default)
SLIDE_HEIGHT_EMU = 6858000      # 7.500"


def _resolve_hymn_end_image_path():
    """Resolves the end-of-hymn banner PNG path (falling back to legacy cross only if missing)."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    for rel in (HYMN_END_BANNER_REL_PATH, HYMN_END_LEGACY_REL_PATH):
        if os.path.exists(rel):
            return rel
        abs_candidate = os.path.join(script_dir, rel)
        if os.path.exists(abs_candidate):
            return abs_candidate
    return None


def _get_hymn_end_default_size_emu(image_path=None):
    """Returns (width_emu, height_emu) for the end-of-hymn image at half the legacy cross height."""
    h_emu = HYMN_END_DEFAULT_H_EMU
    if image_path and os.path.exists(image_path):
        try:
            with Image.open(image_path) as im:
                iw, ih = im.size
                if ih > 0:
                    w_emu = int(round(h_emu * (iw / ih)))
                    return w_emu, h_emu
        except Exception:
            pass
    return HYMN_END_DEFAULT_W_EMU, h_emu


def replace_hymn_end_picture(slide, existing_pic=None, slide_width_emu=None, slide_height_emu=None):
    """
    Replaces any existing end-of-hymn picture (e.g. legacy cross) on `slide` with
    assets/_assets/_hymn_end_banner.png sized to half the previous cross height,
    horizontally centered, with its bottom lined up with the previous cross bottom.
    """
    img_path = _resolve_hymn_end_image_path()
    if not img_path:
        return existing_pic

    slide_w = slide_width_emu if slide_width_emu is not None else SLIDE_WIDTH_EMU
    slide_h = slide_height_emu if slide_height_emu is not None else SLIDE_HEIGHT_EMU
    slide_h_in = slide_h / 914400.0

    target_w, target_h = _get_hymn_end_default_size_emu(img_path)
    bottom_in = min(HYMN_END_DEFAULT_BOTTOM_IN, slide_h_in - 0.20)
    left = (slide_w - target_w) // 2
    top = Inches(bottom_in) - target_h

    if existing_pic is not None:
        parent = existing_pic._element.getparent()
        if parent is not None:
            parent.remove(existing_pic._element)

    return slide.shapes.add_picture(img_path, left, top, target_w, target_h)


def _write_lyrics_paragraphs(
    tf, final_lines, font_sz, author=None, line_spacing=None, blank_pt=10, author_pt=18
):
    """Writes lyrics and optional composer/writer footer into `tf` with uniform body font size."""
    tf.clear()
    for i, line in enumerate(final_lines):
        clean_line = line.replace('\t', '').strip(' \t\r\n\xa0') if line != '' else ''
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = clean_line
        p.alignment = PP_ALIGN.CENTER
        p.font.name = 'Arial'
        p.font.size = font_sz
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_before = Pt(0)
        pPr = p._p.get_or_add_pPr()
        pPr.set('marL', '0')
        pPr.set('indent', '0')
        if line_spacing is not None:
            p.line_spacing = line_spacing
        for r in p.runs:
            r.font.name = 'Arial'
            r.font.size = font_sz

    if author:
        p_blank = tf.add_paragraph()
        p_blank.text = ""
        p_blank.font.size = Pt(blank_pt)
        p_blank.font.name = 'Arial'
        p_blank.space_before = Pt(0)
        pPr_blank = p_blank._p.get_or_add_pPr()
        pPr_blank.set('marL', '0')
        pPr_blank.set('indent', '0')

        author_list = author if isinstance(author, list) else [author]
        for auth_item in author_list:
            for auth_line in str(auth_item).splitlines():
                auth_line = auth_line.replace('\t', '').strip(' \t\r\n\xa0')
                if not auth_line:
                    continue
                if auth_line.startswith('-'):
                    auth_line = auth_line[1:].strip(' \t\r\n\xa0')
                p_auth = tf.add_paragraph()
                p_auth.text = auth_line
                p_auth.alignment = PP_ALIGN.CENTER
                p_auth.font.name = 'Arial'
                p_auth.font.size = Pt(author_pt)
                p_auth.font.bold = True
                p_auth.font.color.rgb = RGBColor(255, 242, 204) # Gold/cream
                p_auth.space_before = Pt(0)
                pPr_auth = p_auth._p.get_or_add_pPr()
                pPr_auth.set('marL', '0')
                pPr_auth.set('indent', '0')
                if line_spacing is not None:
                    p_auth.line_spacing = line_spacing
                for r in p_auth.runs:
                    r.font.name = 'Arial'
                    r.font.size = Pt(author_pt)


_HEADER_TITLES = {
    'entrance', 'advent candle', 'confessio', 'kyrie eleison', 'gloria',
    'response', 'credo', 'offertory', 'sanctus', 'mysterium fideii',
    'mysterium fidei', 'agnus dei', 'communion', 'recessional',
}


def _is_header_text_shape(s):
    """Returns True if `s` is a top section header box rather than a main text body box."""
    if not s.has_text_frame:
        return False
    t = s.text_frame.text.strip().lower()
    if t in _HEADER_TITLES:
        return True
    name_l = s.name.lower()
    if s.top < 600000 and s.height < 1000000 and (
        'title' in name_l or 'text box' in name_l or 'rectangle 2' in name_l
    ):
        return True
    return False


def get_hymn_shapes(slide):
    """Identifies header_shape, lyrics_shape, pic_shape on a hymn or mass-part slide."""
    header_shape = None
    lyrics_candidates = []
    pic_shape = None

    for s in slide.shapes:
        if s.shape_type == 13:  # Picture
            pic_shape = s
        elif s.has_text_frame:
            if _is_header_text_shape(s):
                header_shape = s
            else:
                lyrics_candidates.append(s)

    lyrics_shape = max(lyrics_candidates, key=lambda sh: sh.height) if lyrics_candidates else None

    # Fallback if only a header text frame was found
    if not lyrics_shape and header_shape:
        lyrics_shape = header_shape
        header_shape = None

    return header_shape, lyrics_shape, pic_shape


def get_main_body_shape(slide, slide_index=None):
    """
    Identifies the main text body box on a content slide, or returns None for
    title slides, welcome-card slides, and divider slides.
    """
    if slide_index in (0, 1):
        return None
    if is_divider_slide(slide, slide_index if slide_index is not None else -1):
        return None
    # Skip slides whose text sits inside a decorative backdrop card (e.g., Welcome slide)
    if any('rounded rectangle' in s.name.lower() for s in slide.shapes):
        return None

    candidates = []
    for s in slide.shapes:
        if s.shape_type == 6 or not s.has_text_frame:  # Ignore groups and non-text shapes
            continue
        if _is_header_text_shape(s):
            continue
        if s.height < Inches(2.0):  # Ignore small decorative/helper auto-shapes
            continue
        candidates.append(s)

    if not candidates:
        return None
    return max(candidates, key=lambda sh: sh.height)


def enforce_full_width_body_boxes(prs):
    """
    Presentation-wide rule ensuring the main text body box on any slide that
    contains one spans the full width of the slide so 36pt Arial text fits cleanly.
    """
    slide_w = prs.slide_width
    for idx, slide in enumerate(prs.slides):
        body_shape = get_main_body_shape(slide, idx)
        if body_shape is not None:
            body_shape.left = 0
            body_shape.width = slide_w


def set_slide_header(header_shape, title_text):
    """Updates a hymn slide's top header text while preserving the 40pt bold underlined gold style."""
    if not header_shape or not header_shape.has_text_frame:
        return
    tf = header_shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    pPr = p._p.get_or_add_pPr()
    pPr.set('marL', '0')
    pPr.set('indent', '0')
    r = p.add_run()
    r.text = title_text
    r.font.name = 'Arial'
    r.font.size = Pt(40)
    r.font.bold = True
    r.font.underline = True
    r.font.color.rgb = RGBColor(255, 242, 204)


def populate_lyrics(
    lyrics_shape,
    lines,
    author=None,
    font_size=None,
    pic_shape=None,
    header_shape=None,
    slide_width_emu=None,
    slide_height_emu=None,
):
    """
    Populates lines of lyrics and optional composer/writer footer into a full-width
    body text frame with uniform 36pt Arial default font size and automatic overflow /
    end-of-hymn banner clearance protection.
    """
    slide_w = slide_width_emu if slide_width_emu is not None else SLIDE_WIDTH_EMU
    slide_h = slide_height_emu if slide_height_emu is not None else SLIDE_HEIGHT_EMU
    slide_h_in = slide_h / 914400.0

    # Ensure the main text body box spans the full width of the slide before measuring line wrapping
    lyrics_shape.left = 0
    lyrics_shape.width = slide_w

    tf = lyrics_shape.text_frame

    # Preserve template vertical alignment (leading empty paragraph) and line spacing,
    # but do NOT propagate stray per-paragraph space_before (e.g. Entrance template's 7pt)
    # that pushes lyrics and composer text down into the cross.
    had_leading_blank = len(tf.paragraphs) > 0 and tf.paragraphs[0].text.strip() == ''
    template_line_spacing = tf.paragraphs[0].line_spacing if tf.paragraphs else None

    if font_size is None:
        font_sz = Pt(DEFAULT_BODY_FONT_PT)
    else:
        font_sz = font_size

    final_lines = list(lines)
    if had_leading_blank and final_lines and final_lines[0] != '':
        final_lines.insert(0, '')

    _write_lyrics_paragraphs(
        tf,
        final_lines,
        font_sz=font_sz,
        author=author,
        line_spacing=template_line_spacing,
    )

    has_visible_header = (
        header_shape is not None
        and header_shape.has_text_frame
        and bool(header_shape.text_frame.text.strip())
    )
    if has_visible_header:
        min_top_in = (header_shape.top + header_shape.height) / 914400.0 + 0.12
    else:
        min_top_in = 0.35

    step_down_candidates = (34, 32, 30, 28, 26, 24, 22, 20)

    if pic_shape is not None:
        # 1. Standardize end-of-hymn banner placement (half the legacy cross height,
        #    horizontally centered on slide width, bottom aligned to previous cross bottom).
        pic_default_w, pic_default_h = _get_hymn_end_default_size_emu(_resolve_hymn_end_image_path())
        pic_shape.width = pic_default_w
        pic_shape.height = pic_default_h
        pic_shape.left = (slide_w - pic_default_w) // 2
        pic_bottom_in = min(HYMN_END_DEFAULT_BOTTOM_IN, slide_h_in - 0.20)
        pic_shape.top = Inches(pic_bottom_in) - pic_default_h

        min_gap_in = 0.20
        pic_top_in = pic_shape.top / 914400.0
        y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)

        # Stage A: Move lyrics box upward (up to min_top_in) and drop leading blank if approaching banner
        if y_end_in > pic_top_in - min_gap_in:
            if had_leading_blank and final_lines and final_lines[0] == '':
                final_lines = final_lines[1:]
                _write_lyrics_paragraphs(
                    tf, final_lines, font_sz=font_sz, author=author,
                    line_spacing=template_line_spacing
                )
                y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)
        if y_end_in > pic_top_in - min_gap_in:
            needed = y_end_in - (pic_top_in - min_gap_in)
            cur_top_in = lyrics_shape.top / 914400.0
            new_top_in = max(min_top_in, cur_top_in - needed)
            lyrics_shape.top = Inches(new_top_in)
            y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)

        # Stage B: Gently tighten blank spacer & line spacing if still too close
        cur_ls = template_line_spacing
        cur_blank_pt = 10
        if y_end_in > pic_top_in - min_gap_in:
            for candidate_ls in (0.95, 0.90):
                cur_ls = candidate_ls
                cur_blank_pt = 6
                _write_lyrics_paragraphs(
                    tf, final_lines, font_sz=font_sz, author=author,
                    line_spacing=cur_ls, blank_pt=cur_blank_pt
                )
                y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)
                if y_end_in <= pic_top_in - min_gap_in:
                    break

        # Stage C: Proportionally scale down banner slightly (keeping bottom near slide edge) if still tight
        if y_end_in > pic_top_in - 0.15:
            max_bottom_in = min(7.35, slide_h_in - 0.15)
            target_pic_top_in = y_end_in + 0.15
            default_h_in = pic_default_h / 914400.0
            min_h_in = default_h_in * 0.65
            avail_h_in = max(min_h_in, min(default_h_in, max_bottom_in - target_pic_top_in))
            scale = avail_h_in / default_h_in
            new_h_emu = int(round(pic_default_h * scale))
            new_w_emu = int(round(pic_default_w * scale))
            pic_shape.height = new_h_emu
            pic_shape.width = new_w_emu
            pic_shape.left = (slide_w - new_w_emu) // 2
            pic_shape.top = Inches(max_bottom_in) - new_h_emu
            pic_top_in = pic_shape.top / 914400.0

        # Stage D (last resort): Uniformly step down body font size for ALL body lines together
        if y_end_in > pic_top_in - 0.15:
            for candidate_pt in step_down_candidates:
                if candidate_pt >= font_sz.pt:
                    continue
                auth_pt = min(18, candidate_pt - 4)
                _write_lyrics_paragraphs(
                    tf, final_lines, font_sz=Pt(candidate_pt), author=author,
                    line_spacing=cur_ls or 0.90, blank_pt=6, author_pt=auth_pt
                )
                y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=candidate_pt)
                if y_end_in <= pic_top_in - 0.15:
                    break

        # Keep lyrics frame height cleanly above banner and place banner behind text in z-order
        avail_frame_h = pic_shape.top - lyrics_shape.top - Inches(0.05)
        if avail_frame_h > Inches(1.0):
            lyrics_shape.height = avail_frame_h
        _send_shape_behind(pic_shape, lyrics_shape)
    else:
        # Non-cross slide: ensure 36pt text does not overflow past the bottom edge of the slide
        max_bottom_in = slide_h_in - 0.15
        y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)

        if y_end_in > max_bottom_in and had_leading_blank and final_lines and final_lines[0] == '':
            final_lines = final_lines[1:]
            _write_lyrics_paragraphs(
                tf, final_lines, font_sz=font_sz, author=author,
                line_spacing=template_line_spacing
            )
            y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)

        if y_end_in > max_bottom_in:
            needed = y_end_in - max_bottom_in
            cur_top_in = lyrics_shape.top / 914400.0
            new_top_in = max(min_top_in, cur_top_in - needed)
            lyrics_shape.top = Inches(new_top_in)
            y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)

        cur_ls = template_line_spacing
        if y_end_in > max_bottom_in:
            for candidate_ls in (0.95, 0.90):
                cur_ls = candidate_ls
                _write_lyrics_paragraphs(
                    tf, final_lines, font_sz=font_sz, author=author,
                    line_spacing=cur_ls, blank_pt=6
                )
                y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=font_sz.pt)
                if y_end_in <= max_bottom_in:
                    break

        if y_end_in > max_bottom_in:
            for candidate_pt in step_down_candidates:
                if candidate_pt >= font_sz.pt:
                    continue
                auth_pt = min(18, candidate_pt - 4)
                _write_lyrics_paragraphs(
                    tf, final_lines, font_sz=Pt(candidate_pt), author=author,
                    line_spacing=cur_ls or 0.90, blank_pt=6, author_pt=auth_pt
                )
                y_end_in = estimate_text_frame_bottom_in(lyrics_shape, default_pt=candidate_pt)
                if y_end_in <= max_bottom_in:
                    break

        avail_frame_h = slide_h - lyrics_shape.top - Inches(0.10)
        if avail_frame_h > lyrics_shape.height:
            lyrics_shape.height = avail_frame_h


def clone_slide_to_position(prs, source_slide, insert_before_idx):
    """Clones source_slide and inserts it at insert_before_idx in presentation."""
    dest_slide = prs.slides.add_slide(source_slide.slide_layout)

    # Clear generated placeholders
    spTree = dest_slide.shapes._spTree
    for sp in list(spTree)[2:]:
        spTree.remove(sp)

    # Copy relationships
    rId_map = {}
    for rel_id, rel in source_slide.part.rels.items():
        if rel.reltype.endswith('image'):
            new_rid = dest_slide.part.relate_to(rel.target_part, rel.reltype)
            rId_map[rel_id] = new_rid

    # Copy slide background (<p:bg>) if present (critical for divider slides)
    src_bg = source_slide._element.cSld.find('{http://schemas.openxmlformats.org/presentationml/2006/main}bg')
    if src_bg is not None:
        dest_cSld = dest_slide._element.cSld
        existing_bg = dest_cSld.find('{http://schemas.openxmlformats.org/presentationml/2006/main}bg')
        if existing_bg is not None:
            dest_cSld.remove(existing_bg)
        new_bg = copy.deepcopy(src_bg)
        for old_rid, new_rid in rId_map.items():
            for elem in new_bg.xpath(f'.//*[@*="{old_rid}"]'):
                for attr in elem.attrib:
                    if elem.attrib[attr] == old_rid:
                        elem.attrib[attr] = new_rid
        dest_cSld.insert(0, new_bg)

    # Deep copy shapes
    src_spTree = source_slide.shapes._spTree
    for sp in list(src_spTree)[2:]:
        new_sp = copy.deepcopy(sp)
        for old_rid, new_rid in rId_map.items():
            for elem in new_sp.xpath(f'.//*[@*="{old_rid}"]'):
                for attr in elem.attrib:
                    if elem.attrib[attr] == old_rid:
                        elem.attrib[attr] = new_rid
        spTree.append(new_sp)

    # Move slide ID in presentation to insert_before_idx
    new_sldId = prs.slides._sldIdLst[-1]
    prs.slides._sldIdLst.insert(insert_before_idx, new_sldId)

    return prs.slides[insert_before_idx]


def delete_slides(prs, indices):
    """Deletes slides by presentation index in descending order."""
    for idx in sorted(indices, reverse=True):
        r_id = prs.slides._sldIdLst[idx].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[idx]


def is_divider_slide(slide, slide_index):
    """Determines whether a slide is a divider slide (only background, no text)."""
    if slide_index == 0: # Slide 1 is title slide
        return False
    for shape in slide.shapes:
        if shape.shape_type == 6: # Group
            for sub in shape.shapes:
                if sub.has_text_frame and sub.text_frame.text.strip():
                    return False
        elif shape.has_text_frame and shape.text_frame.text.strip():
            return False
    return True


def remove_adjacent_dividers(prs):
    """Ensures there are NEVER two divider slides next to each other."""
    removed = 0
    i = 0
    while i < len(prs.slides) - 1:
        if is_divider_slide(prs.slides[i], i) and is_divider_slide(prs.slides[i+1], i+1):
            r_id = prs.slides._sldIdLst[i+1].rId
            prs.part.drop_rel(r_id)
            del prs.slides._sldIdLst[i+1]
            removed += 1
        else:
            i += 1
    return removed


def update_divider_background(prs, image_path):
    """
    Replaces the shared divider slide background image (image3.png) with image_path.
    This automatically updates all divider slides and Slide 1 background.
    """
    if not os.path.exists(image_path):
        print(f"[Warning] Background image {image_path} not found. Skipping background update.")
        return

    # Convert/resize image to PNG matching the presentation's aspect ratio (16:9 default, or 4:3 backup)
    im = Image.open(image_path)
    w, h = im.size
    target_ratio = prs.slide_width / prs.slide_height
    current_ratio = w / h
    if abs(current_ratio - target_ratio) > 0.02:
        if current_ratio > target_ratio:
            new_w = int(h * target_ratio)
            left = (w - new_w) // 2
            im = im.crop((left, 0, left + new_w, h))
        else:
            new_h = int(w / target_ratio)
            top = (h - new_h) // 2
            im = im.crop((0, top, w, top + new_h))

    if target_ratio >= 1.6:
        out_w, out_h, ratio_label = 1920, 1080, "16:9"
    else:
        out_w, out_h, ratio_label = 1024, 768, "4:3"

    im = im.resize((out_w, out_h), Image.Resampling.LANCZOS)
    import io
    buf = io.BytesIO()
    im.save(buf, format='PNG')
    png_bytes = buf.getvalue()

    # Find image3.png part from slide 3 (divider)
    slide3 = prs.slides[2]
    blip = slide3.background._element.xpath('.//a:blip/@r:embed')[0]
    img_part = slide3.part.rels[blip].target_part
    img_part._blob = png_bytes
    print(f"[Success] Updated divider background using {image_path} ({out_w}x{out_h} {ratio_label})")


def expand_celebration_title(title):
    """Expands abbreviated 'Sun' to 'Sunday' and 'Ord' to 'Ordinary' for presentation display."""
    if not title:
        return title
    title = re.sub(r'\bSun\b', 'Sunday', title, flags=re.IGNORECASE)
    title = re.sub(r'\bOrd\b', 'Ordinary', title, flags=re.IGNORECASE)
    return title


def _estimate_title_width_emu(text, font_size_pt):
    """Estimates rendered single-line width (in EMU) of bold Arial heading text."""
    # Try measuring with a real bold sans-serif font via Pillow if available
    font_candidates = [
        '/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf',
        '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
        '/usr/share/fonts/liberation/LiberationSans-Bold.ttf',
        '/usr/share/fonts/TTF/DejaVuSans-Bold.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
    ]
    px_size = max(12, round(font_size_pt * 96 / 72))
    try:
        from PIL import ImageFont
        for fp in font_candidates:
            if os.path.exists(fp):
                fnt = ImageFont.truetype(fp, px_size)
                bbox = fnt.getbbox(text)
                text_px = bbox[2] - bbox[0]
                # 1 px @ 96 dpi = 9525 EMU; add 18% breathing room for cross-platform metrics & banner padding
                return int(text_px * 9525 * 1.18)
    except Exception:
        pass
    # Conservative fallback: average bold Arial char width ~ 0.62 * em
    avg_char_pt = font_size_pt * 0.62
    text_pt = len(text) * avg_char_pt * 1.18
    return int(text_pt * 12700)


def update_title_slide(prs, title_text):
    """
    Updates Slide 1 with Catholic Church week title (e.g. '28th Sunday in Ordinary Time').
    Scales the heading banner/text box width to fit the text on a single line,
    capped at 95% of the total slide width, and keeps it horizontally centered.
    """
    slide1 = prs.slides[0]
    # Shape 0 is GROUP containing banner picture and text box
    grp = slide1.shapes[0]
    txt_box = grp.shapes[1]
    tf = txt_box.text_frame
    expanded_title = expand_celebration_title(title_text).replace('\t', '').strip(' \t\r\n\xa0')
    tf.text = expanded_title

    slide_w = int(prs.slide_width)
    max_w = int(slide_w * 0.95)
    font_pt = 32

    # Account for inner text-box insets + small horizontal margin inside group
    inset_emu = int(Inches(0.5))
    needed_w = _estimate_title_width_emu(expanded_title, font_pt) + inset_emu

    # If text at 32pt would exceed 95% of slide width, step down font size so it stays single-line
    if needed_w > max_w:
        target_w = max_w
        while font_pt > 20 and (_estimate_title_width_emu(expanded_title, font_pt) + inset_emu) > max_w:
            font_pt -= 1
    else:
        target_w = max(int(grp.width), needed_w)
        target_w = min(target_w, max_w)

    grp.width = target_w
    grp.left = (slide_w - target_w) // 2

    for p in tf.paragraphs:
        p.font.name = 'Arial'
        p.font.size = Pt(font_pt)
        p.font.bold = True
        p.alignment = PP_ALIGN.CENTER
        pPr = p._p.get_or_add_pPr()
        pPr.set('marL', '0')
        pPr.set('indent', '0')
        for r in p.runs:
            r.font.name = 'Arial'
            r.font.size = Pt(font_pt)
    print(f"[Success] Title slide updated ({font_pt}pt, width={grp.width/slide_w*100:.1f}% of slide): '{expanded_title}'")


def _set_bu_none(ppr_elem):
    """Removes inherited bullet definitions from a pPr/lvl*pPr XML element and inserts <a:buNone/>."""
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls, qn

    bullet_tags = {
        qn('a:buClrTx'), qn('a:buClr'),
        qn('a:buSzTx'), qn('a:buSzPct'), qn('a:buSzPts'),
        qn('a:buFontTx'), qn('a:buFont'),
        qn('a:buNone'), qn('a:buAutoNum'), qn('a:buChar'), qn('a:buBlip'),
    }
    for child in list(ppr_elem):
        if child.tag in bullet_tags:
            ppr_elem.remove(child)

    bu_none = parse_xml(f'<a:buNone {nsdecls("a")}/>')
    # Schema order: buNone must appear before tabLst, defRPr, extLst
    before_tags = {qn('a:tabLst'), qn('a:defRPr'), qn('a:extLst')}
    insert_idx = len(ppr_elem)
    for i, child in enumerate(ppr_elem):
        if child.tag in before_tags:
            insert_idx = i
            break
    ppr_elem.insert(insert_idx, bu_none)


def enforce_center_alignment(prs):
    """
    Presentation-wide rule to ensure:
    1. All text across all shapes, groups, and slides is centre-aligned.
    2. All margins (marL) and first-line indents (indent) are 0 to prevent off-center lines.
    3. All tabs are removed, and leading/trailing spaces are stripped from all lines and runs.
    4. All fonts use Arial.
    5. All inherited bullets (e.g. U+F0A8 buChar in template lstStyle/masters/layouts) are
       replaced with <a:buNone/> so WPS Office never renders stray square box glyphs.
    """
    def strip_lst_style_bullets(root_elem):
        for elem in root_elem.xpath('.//a:lstStyle/*'):
            elem.set('marL', '0')
            elem.set('indent', '0')
            _set_bu_none(elem)
        # Also catch any <a:buChar>/<a:buAutoNum>/<a:buBlip> in slideMaster txStyles or layouts
        for parent in root_elem.xpath('.//a:buChar/.. | .//a:buAutoNum/.. | .//a:buBlip/..'):
            _set_bu_none(parent)

    def align_shape(shape):
        if shape.shape_type == 6:  # GROUP shape
            for subshape in shape.shapes:
                align_shape(subshape)
        elif shape.has_text_frame:
            # Enforce XML typeface attributes to Arial
            for elem in shape._element.xpath('.//a:latin | .//a:cs | .//a:ea'):
                elem.set('typeface', 'Arial')

            # Zero out marL/indent and disable bullets in lstStyle
            strip_lst_style_bullets(shape._element)

            for p in shape.text_frame.paragraphs:
                pPr = p._p.get_or_add_pPr()
                pPr.set('marL', '0')
                pPr.set('indent', '0')
                _set_bu_none(pPr)

                # Remove any tab characters/elements
                for tab in p._p.xpath('.//a:tab'):
                    parent = tab.getparent()
                    if parent is not None:
                        parent.remove(tab)

                # Clean leading and trailing whitespace and tabs from text and runs
                raw_text = p.text
                if '\t' in raw_text or raw_text.startswith(' ') or raw_text.endswith(' ') or '\xa0' in raw_text:
                    cleaned_text = raw_text.replace('\t', '').strip(' \t\r\n\xa0')
                    if p.runs:
                        for r in p.runs:
                            r.text = r.text.replace('\t', '')
                        for r in p.runs:
                            if r.text:
                                r.text = r.text.lstrip(' \t\r\n\xa0')
                                break
                        for r in reversed(p.runs):
                            if r.text:
                                r.text = r.text.rstrip(' \t\r\n\xa0')
                                break
                    else:
                        p.text = cleaned_text

                p.alignment = PP_ALIGN.CENTER
                p.font.name = 'Arial'
                for r in p.runs:
                    r.font.name = 'Arial'

    # Strip inherited bullet definitions from all slide masters and layouts as well
    for master in prs.slide_masters:
        strip_lst_style_bullets(master._element)
        for layout in master.slide_layouts:
            strip_lst_style_bullets(layout._element)

    for slide in prs.slides:
        for shape in slide.shapes:
            align_shape(shape)


def update_response_slide(prs, response_lines):
    """Updates Slide 18 with Responsorial Psalm refrain using uniform 36pt Arial default."""
    # Find response slide (Slide 18 in template)
    slide18 = prs.slides[17]
    sub = get_main_body_shape(slide18, 17) or slide18.shapes[0]
    sub.left = 0
    sub.width = prs.slide_width

    tf = sub.text_frame
    tf.clear()

    cleaned_lines = [line.replace('\t', '').strip(' \t\r\n\xa0') for line in response_lines]
    cleaned_lines = [line for line in cleaned_lines if line]
    font_sz = Pt(DEFAULT_BODY_FONT_PT)

    for i, clean_line in enumerate(cleaned_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = clean_line
        p.alignment = PP_ALIGN.CENTER
        p.font.name = 'Arial'
        p.font.size = font_sz
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        pPr = p._p.get_or_add_pPr()
        pPr.set('marL', '0')
        pPr.set('indent', '0')
        for r in p.runs:
            r.font.name = 'Arial'
            r.font.size = font_sz

    print(f"[Success] Response slide updated ({font_sz.pt:.0f}pt): {' / '.join(cleaned_lines)}")


def expand_template_sections(prs, hymn_setup, advent_week=None):
    """
    Dynamically expands template slides and section mappings:
    - During Advent (weeks 1..4 only), inserts a 2-slide Advent Candle section
      (verse + chorus) and trailing divider immediately after the Entrance hymn.
    - If hymn_setup contains more than 3 offertory hymns or more than 2 communion hymns,
      clones prototype sections and inserts them with divider slides.
    Returns (expanded_template_sections, optional_hymn_sections).
    """
    sections = [list(item) for item in copy.deepcopy(TEMPLATE_SECTIONS)]

    # Prototypes from initial template (captured before any slide insertions):
    # entrance_hymn: slides 3 (header), 4 (middle), 5 (last with cross); divider: slide 6
    # offertory_3: slides 35, 36, 37; divider: slide 38
    # communion_2: slides 51, 52, 53; divider: slide 54
    entrance_first_proto = prs.slides[3]
    entrance_last_proto = prs.slides[5]
    entrance_divider_proto = prs.slides[6]
    offertory_proto = [prs.slides[35], prs.slides[36], prs.slides[37]]
    off_divider_proto = prs.slides[38]
    communion_proto = [prs.slides[51], prs.slides[52], prs.slides[53]]
    comm_divider_proto = prs.slides[54]

    # Advent Rule: For each week in Advent (1..4) automatically — or week 5 when explicitly
    # requested via CLI — insert a 2-slide Advent Candle section (verse + chorus) right after
    # the Entrance hymn.
    if advent_week in (1, 2, 3, 4, 5):
        confessio_pos = [s[0] for s in sections].index('confessio')
        insert_pos = sections[confessio_pos][1][0]
        clone_slide_to_position(prs, entrance_first_proto, insert_pos)
        clone_slide_to_position(prs, entrance_last_proto, insert_pos + 1)
        clone_slide_to_position(prs, entrance_divider_proto, insert_pos + 2)
        sections.insert(confessio_pos, ['advent_candle', [insert_pos, insert_pos + 1]])
        sections.insert(confessio_pos + 1, ['divider', [insert_pos + 2]])
        for s in sections[confessio_pos + 2:]:
            s[1] = [idx + 3 for idx in s[1]]
        print(f"[Advent Rule] Added 2-slide Advent Candle section for Week {advent_week} (slides {insert_pos}..{insert_pos+2})")

    # Check max offertory index in setup
    off_nums = [int(m.group(1)) for k in hymn_setup for m in [re.match(r'^offertory_(\d+)$', k)] if m]
    max_off = max(off_nums) if off_nums else 3

    if max_off > 3:
        for off_num in range(4, max_off + 1):
            sanctus_pos = [s[0] for s in sections].index('sanctus')
            insert_pos = sections[sanctus_pos][1][0]
            clone_slide_to_position(prs, offertory_proto[0], insert_pos)
            clone_slide_to_position(prs, offertory_proto[1], insert_pos + 1)
            clone_slide_to_position(prs, offertory_proto[2], insert_pos + 2)
            clone_slide_to_position(prs, off_divider_proto, insert_pos + 3)
            sections.insert(sanctus_pos, [f'offertory_{off_num}', [insert_pos, insert_pos + 1, insert_pos + 2]])
            sections.insert(sanctus_pos + 1, ['divider', [insert_pos + 3]])
            for s in sections[sanctus_pos + 2:]:
                s[1] = [idx + 4 for idx in s[1]]
            print(f"[Expand] Added template slides for offertory_{off_num} (slides {insert_pos}..{insert_pos+3})")

    # Check max communion index in setup
    comm_nums = [int(m.group(1)) for k in hymn_setup for m in [re.match(r'^communion_(\d+)$', k)] if m]
    max_comm = max(comm_nums) if comm_nums else 2

    if max_comm > 2:
        for comm_num in range(3, max_comm + 1):
            michael_pos = [s[0] for s in sections].index('prayer_to_st_michael')
            insert_pos = sections[michael_pos][1][0]
            clone_slide_to_position(prs, communion_proto[0], insert_pos)
            clone_slide_to_position(prs, communion_proto[1], insert_pos + 1)
            clone_slide_to_position(prs, communion_proto[2], insert_pos + 2)
            clone_slide_to_position(prs, comm_divider_proto, insert_pos + 3)
            sections.insert(michael_pos, [f'communion_{comm_num}', [insert_pos, insert_pos + 1, insert_pos + 2]])
            sections.insert(michael_pos + 1, ['divider', [insert_pos + 3]])
            for s in sections[michael_pos + 2:]:
                s[1] = [idx + 4 for idx in s[1]]
            print(f"[Expand] Added template slides for communion_{comm_num} (slides {insert_pos}..{insert_pos+3})")

    optional_hymn_sections = {
        s[0] for s in sections
        if s[0].startswith('offertory_') or s[0].startswith('communion_')
    }

    return [(item[0], item[1]) for item in sections], optional_hymn_sections


MASS_PARTS = {
    'kyrie_eleison': '1_kyrie.md',
    'gloria': '2_gloria.md',
    'sanctus': '3_sanctus.md',
    'mysterium_fideii': '4_mysterium_fideii.md',
    'agnus_dei': '5_agnus_dei.md',
}

MASS_FOLDER_MAP = {
    'mass_of_renew': 'Mass_of_Renew',
    'mass_of_renewal': 'Mass_of_Renew',
    'renew': 'Mass_of_Renew',
    'christ_the_saviour': 'Christ_the_Saviour',
    'mass_of_christ_the_saviour': 'Christ_the_Saviour',
    'st_john': 'St_John',
    'mass_of_st_john': 'St_John',
    'st_thomas_moore': 'St_Thomas_Moore',
    'mass_of_st_thomas_moore': 'St_Thomas_Moore',
    'st_thomas_more': 'St_Thomas_Moore',
    'mass_of_st_thomas_more': 'St_Thomas_Moore',
}


def resolve_mass_setting(setting_name):
    """Resolves mass setting name from CSV to folder name in assets/Masses/."""
    if not setting_name:
        return 'Mass_of_Renew'
    clean = re.sub(r'[^a-z0-9]+', '_', setting_name.strip().lower()).strip('_')
    if clean in MASS_FOLDER_MAP:
        return MASS_FOLDER_MAP[clean]
    for k, v in MASS_FOLDER_MAP.items():
        if k in clean or clean in k:
            return v
    return 'Mass_of_Renew'


def populate_mass_part(prs, sec_name, slide_indices, md_file_path):
    """Populates mass part slides from markdown, cloning or deleting slides as needed."""
    if not os.path.exists(md_file_path):
        print(f"[Warning] Mass part file '{md_file_path}' not found.")
        return

    verses, author = parse_hymn_markdown(md_file_path)
    if not verses:
        print(f"[Warning] No verses parsed from '{md_file_path}'.")
        return

    N = len(verses)
    M = len(slide_indices)
    print(f"[Populate Mass] Section '{sec_name}' from '{md_file_path}' ({N} verses, author: {repr(author)})")

    slide_w = prs.slide_width
    slide_h = prs.slide_height

    if M == 1 and N > 1:
        h0, l0, _ = get_hymn_shapes(prs.slides[slide_indices[0]])
        populate_lyrics(l0, verses[0], header_shape=h0, slide_width_emu=slide_w, slide_height_emu=slide_h)
        insert_pos = slide_indices[0] + 1
        template_to_clone = prs.slides[slide_indices[0]]
        for v_i in range(1, N):
            new_slide = clone_slide_to_position(prs, template_to_clone, insert_pos)
            h_new, l_new, _ = get_hymn_shapes(new_slide)
            if h_new and h_new != l_new:
                h_new.text_frame.clear()
            is_last = (v_i == N - 1)
            populate_lyrics(
                l_new, verses[v_i], author=author if is_last else None,
                header_shape=h_new, slide_width_emu=slide_w, slide_height_emu=slide_h
            )
            insert_pos += 1
        return

    if N <= M:
        for i in range(N - 1):
            h, l, _ = get_hymn_shapes(prs.slides[slide_indices[i]])
            populate_lyrics(l, verses[i], header_shape=h, slide_width_emu=slide_w, slide_height_emu=slide_h)
        h_last, l_last, _ = get_hymn_shapes(prs.slides[slide_indices[N - 1]])
        populate_lyrics(l_last, verses[N - 1], author=author, header_shape=h_last, slide_width_emu=slide_w, slide_height_emu=slide_h)
        if M > N:
            delete_slides(prs, slide_indices[N:])
    else:
        for i in range(M - 1):
            h, l, _ = get_hymn_shapes(prs.slides[slide_indices[i]])
            populate_lyrics(l, verses[i], header_shape=h, slide_width_emu=slide_w, slide_height_emu=slide_h)
        last_slide_idx = slide_indices[-1]
        template_to_clone = prs.slides[slide_indices[-1]]
        for v_i in range(M - 1, N - 1):
            new_slide = clone_slide_to_position(prs, template_to_clone, last_slide_idx)
            h_new, l_new, _ = get_hymn_shapes(new_slide)
            if h_new and h_new != l_new:
                h_new.text_frame.clear()
            populate_lyrics(l_new, verses[v_i], header_shape=h_new, slide_width_emu=slide_w, slide_height_emu=slide_h)
            last_slide_idx += 1
        h_last, l_last, _ = get_hymn_shapes(prs.slides[last_slide_idx])
        populate_lyrics(l_last, verses[-1], author=author, header_shape=h_last, slide_width_emu=slide_w, slide_height_emu=slide_h)


def update_webapp_history(hymn_setup, target_date, title_text, history_path=None):
    """
    Saves or updates the generated mass entry in webapp/history.json so that the
    webapp always reflects the most recent masses, even when presentations are
    generated via the CLI or agy skill.
    """
    if history_path is None:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        history_path = os.path.join(base_dir, 'webapp', 'history.json')

    date_str = target_date.strftime("%Y-%m-%d") if hasattr(target_date, 'strftime') else str(target_date)
    cycle = get_liturgical_cycle_letter(target_date)
    expanded_title = expand_celebration_title(title_text)
    short_title = expanded_title.replace("Sunday", "Sun").replace("Ordinary", "Ord")
    if f"Year {cycle}" not in short_title and f"Yr {cycle}" not in short_title:
        short_title = f"{short_title} (Year {cycle})"

    # Collect offertories in order
    offertory_keys = sorted([k for k in hymn_setup if re.match(r'^offertory_\d+$', k)],
                            key=lambda x: int(x.split('_')[1]))
    offertories = [hymn_setup[k] for k in offertory_keys if hymn_setup[k]]
    if not offertories and hymn_setup.get('offertory_1'):
        offertories = [hymn_setup['offertory_1']]

    # Collect communions in order
    communion_keys = sorted([k for k in hymn_setup if re.match(r'^communion_\d+$', k)],
                            key=lambda x: int(x.split('_')[1]))
    communions = [hymn_setup[k] for k in communion_keys if hymn_setup[k]]
    if not communions and hymn_setup.get('communion_1'):
        communions = [hymn_setup['communion_1']]

    raw_mass = hymn_setup.get('mass_setting', 'mass_of_renew')
    mass_id = str(raw_mass).lower().replace(' ', '_')
    if 'renew' in mass_id:
        mass_id = 'mass_of_renew'
    elif 'christ' in mass_id:
        mass_id = 'mass_of_christ_the_saviour'
    elif 'john' in mass_id:
        mass_id = 'mass_of_st_john'
    elif 'thomas' in mass_id or 'moore' in mass_id:
        mass_id = 'mass_of_st_thomas_moore'

    entry = {
        "date": date_str,
        "sundayTitle": short_title,
        "massSetting": mass_id,
        "entrance": hymn_setup.get('entrance_hymn', ''),
        "offertory": offertories,
        "communion": communions,
        "recessional": hymn_setup.get('recessional_hymn', '')
    }

    history = []
    if os.path.exists(history_path):
        try:
            with open(history_path, 'r', encoding='utf-8') as f:
                history = json.load(f)
                if not isinstance(history, list):
                    history = []
        except Exception as e:
            print(f"[Warning] Could not read existing {history_path}: {e}")

    # Remove existing entry for same date if present
    history = [m for m in history if m.get('date') != date_str]
    # Insert new entry at top
    history.insert(0, entry)
    # Sort descending by date
    history.sort(key=lambda x: x.get('date', ''), reverse=True)
    history = history[:15]

    try:
        os.makedirs(os.path.dirname(history_path), exist_ok=True)
        with open(history_path, 'w', encoding='utf-8') as f:
            json.dump(history, f, indent=2, ensure_ascii=False)
        print(f"[Auto-Sync] Updated webapp mass history in {history_path} for {date_str} ({short_title})")
    except Exception as e:
        print(f"[Warning] Failed to write {history_path}: {e}")

    # Also embed directly into webapp/index.html so offline, local file://, and GitHub Pages get instant updates
    html_path = os.path.join(os.path.dirname(history_path), 'index.html')
    if os.path.exists(html_path):
        try:
            with open(html_path, 'r', encoding='utf-8') as hf:
                html_content = hf.read()
            history_json = json.dumps(history, indent=6)
            new_html = re.sub(
                r'let DEFAULT_MASS_HISTORY = \[.*?\];',
                lambda m: f'let DEFAULT_MASS_HISTORY = {history_json};',
                html_content,
                flags=re.DOTALL
            )
            if new_html != html_content:
                with open(html_path, 'w', encoding='utf-8') as hf:
                    hf.write(new_html)
                print(f"[Auto-Sync] Embedded updated mass history into {html_path}")
        except Exception as e:
            print(f"[Warning] Failed to embed history into {html_path}: {e}")


def generate_presentation(csv_path, template_path, output_path, title_text=None, response_text=None, image_path=None, target_date=None, advent_candle_week=None):
    """Main generation workflow."""
    print("=" * 60)
    print("Mass PowerPoint Presentation Generator")
    print("=" * 60)

    # 1. Parse CSV first so an embedded date;YYYY-MM-DD can drive liturgical lookup
    print(f"Loading hymn setup from: {csv_path}")
    hymn_setup = parse_setup_csv(csv_path)
    for k, v in hymn_setup.items():
        print(f"  {k}: {v}")

    # 2. Liturgical Date & Online Lookup
    if target_date is None and hymn_setup.get('date'):
        raw_date = hymn_setup['date'].strip()
        for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d'):
            try:
                target_date = datetime.datetime.strptime(raw_date, fmt).date()
                print(f"[CSV] Using target date from CSV: {target_date}")
                break
            except ValueError:
                continue
        if target_date is None:
            print(f"[Warning] Could not parse date '{raw_date}' from CSV; falling back to upcoming Sunday.")

    if target_date is None:
        target_date = get_upcoming_sunday()
    print(f"Target Liturgical Date: {target_date} ({target_date.strftime('%A')})")

    if not title_text or not response_text:
        fetched_title, fetched_resp = fetch_liturgical_info(target_date)
        if not title_text and fetched_title:
            title_text = fetched_title
        if not response_text and fetched_resp:
            response_text = fetched_resp

    if not title_text:
        title_text = "27th Sunday in Ordinary Time"
    if not response_text:
        response_text = "The vineyard of the Lord is the house of Israel."

    print(f"Liturgical Title: {title_text}")
    print(f"Psalm Response Refrain: {response_text}")

    # Allow CSV / setup message to supply response refrain or celebration title
    if hymn_setup.get('response'):
        response_text = hymn_setup['response']
        print(f"Overriding Psalm Response Refrain from CSV: {response_text}")
    if hymn_setup.get('celebration_title'):
        title_text = expand_celebration_title(hymn_setup['celebration_title'])
        print(f"Overriding Liturgical Title from CSV: {title_text}")

    raw_mass = hymn_setup.get('mass_setting', 'Mass of Renew')
    mass_folder = resolve_mass_setting(raw_mass)
    print(f"Selected Mass Setting: {mass_folder} (input: '{raw_mass}')")

    # 3. Load Presentation Template
    print(f"Loading template: {template_path}")
    prs = Presentation(template_path)

    # 4. Update Divider Background Image
    if image_path and os.path.exists(image_path):
        update_divider_background(prs, image_path)
    elif os.path.exists("assets/divider_theme.png"):
        update_divider_background(prs, "assets/divider_theme.png")
    else:
        print("[Info] No custom divider image found; keeping template background.")

    # 5. Update Title Slide & Response Slide
    update_title_slide(prs, title_text)
    update_response_slide(prs, format_psalm_response(response_text))

    # 6. Process Sections (Backwards to preserve slide index stability)
    advent_week = advent_candle_week if advent_candle_week is not None else get_advent_week(title_text, target_date)
    if advent_week:
        label = "Explicit override" if advent_candle_week is not None else f"Detected Advent Week {advent_week}"
        print(f"[Advent Rule] {label} -> will insert 'Advent Candle' (light_the_advent_candle_{advent_week}) after Entrance hymn.")

    template_sections, optional_hymn_sections = expand_template_sections(prs, hymn_setup, advent_week=advent_week)
    sections_reversed = list(reversed(template_sections))

    for sec_name, slide_indices in sections_reversed:
        # Advent Candle (2 slides: relevant week's verse with title "Advent Candle", then chorus)
        if sec_name == 'advent_candle':
            advent_hymn_key = f'light_the_advent_candle_{advent_week}'
            advent_path = resolve_hymn_file(advent_hymn_key)
            if not advent_path:
                print(f"[Warning] Advent Candle file '{advent_hymn_key}' not found in assets.")
                continue
            verses, author = parse_hymn_markdown(advent_path)
            if len(verses) < 2:
                print(f"[Warning] Expected 2 sections (verse + chorus) in '{advent_path}', found {len(verses)}.")
                continue
            slide0 = prs.slides[slide_indices[0]]
            slide1 = prs.slides[slide_indices[1]]
            h0, l0, _ = get_hymn_shapes(slide0)
            h1, l1, p1 = get_hymn_shapes(slide1)
            set_slide_header(h0, "Advent Candle")
            populate_lyrics(l0, verses[0], header_shape=h0, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            if h1 and h1 != l1:
                h1.text_frame.clear()
            p1 = replace_hymn_end_picture(slide1, p1, prs.slide_width, prs.slide_height)
            populate_lyrics(l1, verses[1], author=author, pic_shape=p1, header_shape=h1, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            print(f"[Populate Advent] Section 'advent_candle' with '{advent_hymn_key}' (2 slides: verse + chorus)")
            continue

        # Check if this is one of the 5 mass parts
        if sec_name in MASS_PARTS:
            md_path = os.path.join('assets', 'Masses', mass_folder, MASS_PARTS[sec_name])
            populate_mass_part(prs, sec_name, slide_indices, md_path)
            continue

        if 'hymn' not in sec_name and 'offertory' not in sec_name and 'communion' not in sec_name:
            continue

        is_optional = sec_name in optional_hymn_sections
        hymn_key = hymn_setup.get(sec_name)

        if not hymn_key:
            if is_optional:
                # Remove this hymn section AND the divider slide following it
                # Find divider slide after this section in template_sections
                sec_pos = [s[0] for s in template_sections].index(sec_name)
                next_sec_name, next_sec_indices = template_sections[sec_pos + 1]
                to_delete = list(slide_indices)
                if next_sec_name == 'divider':
                    to_delete.extend(next_sec_indices)
                print(f"[Remove] Section '{sec_name}' omitted from CSV. Deleting slides {to_delete}...")
                delete_slides(prs, to_delete)
            continue

        # Hymn is present: resolve markdown file
        hymn_path = resolve_hymn_file(hymn_key)
        if not hymn_path:
            print(f"[Warning] Hymn file for '{hymn_key}' not found in assets. Leaving placeholder.")
            continue

        verses, author = parse_hymn_markdown(hymn_path)
        if not verses:
            print(f"[Warning] No verses parsed from '{hymn_path}'.")
            continue

        print(f"[Populate] Section '{sec_name}' with '{hymn_key}' ({len(verses)} verses, author: {repr(author)})")

        N = len(verses)
        s0_idx, s1_idx, s2_idx = slide_indices[0], slide_indices[1], slide_indices[2]
        slide0 = prs.slides[s0_idx]
        slide1 = prs.slides[s1_idx]
        slide2 = prs.slides[s2_idx]

        h0, l0, p0 = get_hymn_shapes(slide0)
        h1, l1, p1 = get_hymn_shapes(slide1)
        h2, l2, p2 = get_hymn_shapes(slide2)

        if N >= 3:
            # Verse 1 -> slide0
            populate_lyrics(l0, verses[0], header_shape=h0, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            # Verse 2 -> slide1
            populate_lyrics(l1, verses[1], header_shape=h1, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)

            # If N > 3, clone slide1 for verses 2 through N-2
            if N > 3:
                # We need to insert before slide2 (current s2_idx)
                # Each insertion shifts s2_idx by 1, so inserting at s2_idx repeatedly places them in order!
                for v_i in range(2, N - 1):
                    new_slide = clone_slide_to_position(prs, slide1, s2_idx)
                    new_h, new_l, _ = get_hymn_shapes(new_slide)
                    populate_lyrics(new_l, verses[v_i], header_shape=new_h, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
                    s2_idx += 1 # update slide2 index

            # Last verse -> slide2 with author and end-of-hymn banner collision protection
            p2 = replace_hymn_end_picture(slide2, p2, prs.slide_width, prs.slide_height)
            populate_lyrics(l2, verses[-1], author=author, pic_shape=p2, header_shape=h2, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)

        elif N == 2:
            populate_lyrics(l0, verses[0], header_shape=h0, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            p2 = replace_hymn_end_picture(slide2, p2, prs.slide_width, prs.slide_height)
            populate_lyrics(l2, verses[1], author=author, pic_shape=p2, header_shape=h2, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            # Delete middle slide
            delete_slides(prs, [s1_idx])

        elif N == 1:
            # Add _hymn_end_banner.png to slide0 before laying out so clearance above the banner is guaranteed
            pic0 = replace_hymn_end_picture(slide0, p0, prs.slide_width, prs.slide_height)
            populate_lyrics(l0, verses[0], author=author, pic_shape=pic0, header_shape=h0, slide_width_emu=prs.slide_width, slide_height_emu=prs.slide_height)
            # Delete middle and last slide
            delete_slides(prs, [s1_idx, s2_idx])

    # 7. Remove adjacent dividers (guarantee rule)
    removed_adj = remove_adjacent_dividers(prs)
    if removed_adj > 0:
        print(f"[Sanity Check] Removed {removed_adj} adjacent divider slide(s).")

    # 8. Enforce rules: full-width main text body boxes & centre-aligned Arial text across all slides
    enforce_full_width_body_boxes(prs)
    enforce_center_alignment(prs)

    # 9. Determine Output Path and Save Final Presentation
    if not output_path or output_path == "mass_presentation.pptx":
        cycle_letter = get_liturgical_cycle_letter(target_date)
        expanded_title = expand_celebration_title(title_text)
        clean_title = re.sub(r'[\\/*?:"<>|]', '', expanded_title).strip()
        dynamic_filename = f"{clean_title} y{cycle_letter} {target_date.year}.pptx"
        if output_path and os.path.dirname(output_path):
            output_path = os.path.join(os.path.dirname(output_path), dynamic_filename)
        else:
            output_path = dynamic_filename

    prs.save(output_path)
    if os.path.abspath(output_path) != os.path.abspath("mass_presentation.pptx"):
        try:
            import shutil
            shutil.copy2(output_path, "mass_presentation.pptx")
        except Exception:
            pass

    # 10. Automatically sync generated mass into webapp/history.json
    try:
        update_webapp_history(hymn_setup, target_date, title_text)
    except Exception as e:
        print(f"[Warning] Failed to auto-sync webapp mass history: {e}")

    print(f"\n[Done] Successfully generated presentation: {output_path} (Total slides: {len(prs.slides)})")
    print("=" * 60)
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Automate Catholic Mass PowerPoint generation.")
    parser.add_argument("--csv", default="mass_setup.csv", help="Path to input CSV setup file.")
    parser.add_argument("--template", default=DEFAULT_TEMPLATE_PATH, help="Path to PowerPoint template (default: mass_template_16x9.pptx; mass_template.pptx kept as 4:3 backup).")
    parser.add_argument("--output", default=None, help="Path for generated output presentation (defaults to Slide 1 title + cycle + year).")
    parser.add_argument("--title", default=None, help="Override title slide text (e.g. '27th Sunday in Ordinary Time').")
    parser.add_argument("--response", default=None, help="Override responsorial psalm response text.")
    parser.add_argument("--image", default=None, help="Path to 16:9 background image for divider slides.")
    parser.add_argument("--date", default=None, help="Target date in YYYY-MM-DD format (defaults to upcoming Sunday).")
    parser.add_argument("--advent-candle", type=int, choices=[1, 2, 3, 4, 5], default=None, help="Explicitly insert 'Advent Candle' 2-slide section (verse + chorus) for light_the_advent_candle_<N>.")
    parser.add_argument("--sync-catalog", action="store_true", help="Sync assets catalog to webapp/hymns.json.")

    args = parser.parse_args()

    if args.sync_catalog:
        from sync_catalog import sync_catalog
        sync_catalog()
        return

    target_date = None
    if args.date:
        try:
            target_date = datetime.date.fromisoformat(args.date)
        except ValueError:
            print(f"[Error] Invalid date format '{args.date}'. Expected YYYY-MM-DD.")
            sys.exit(1)

    generate_presentation(
        csv_path=args.csv,
        template_path=args.template,
        output_path=args.output,
        title_text=args.title,
        response_text=args.response,
        image_path=args.image,
        target_date=target_date,
        advent_candle_week=args.advent_candle
    )


if __name__ == "__main__":
    main()
