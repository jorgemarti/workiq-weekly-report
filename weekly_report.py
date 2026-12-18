#!/usr/bin/env python3
"""Weekly work report and timesheet from your Microsoft 365 activity, via the Microsoft Work IQ CLI (read-only)."""
from __future__ import annotations

import argparse
import csv
import io
import json
import math
import os
import re
import shlex
import subprocess
import sys
import tempfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from zoneinfo import ZoneInfo

APP_DIR = Path(__file__).resolve().parent
DEFAULT_CLI = 'npx -y @microsoft/workiq@1'
COLUMNS = ['project', 'suggested_percent', 'percent', 'confidence', 'evidence_count']
SOURCE_TYPES = {'email', 'teams', 'meeting', 'file'}
PARTICIPATION = {'active_contribution', 'active_coordination'}
INTENSITIES = {'implementation': 5, 'investigation': 4, 'review': 3, 'coordination': 2, 'administration': 1}
STATUSES = {'completed', 'in_progress', 'blocked', 'unknown'}
# Links to these hosts are plausible Microsoft 365 evidence even when Work IQ did not list them as a citation.
M365_HOSTS = ('teams.microsoft.com', 'teams.cloud.microsoft', 'outlook.office.com', 'outlook.office365.com',
              'outlook.cloud.microsoft', 'loop.cloud.microsoft', '.sharepoint.com')
# Query parameters that differ between links to the same item and carry no identity.
VOLATILE_PARAMS = {'entityrepresentationid'}
UNCITED_WEIGHT = 0.5
QUERIES = [
    ('email', 'Sent emails and direct-to-me email threads that I substantively responded to or worked from. Exclude alerts, bulk notifications, newsletters, FYI-only messages and CC-only messages without demonstrated action.'),
    ('teams', 'Teams chats AND Teams channel posts/replies in which I contributed, answered, investigated, or coordinated. Exclude passive reading, bot notifications and general channel noise.'),
    ('meeting_file', 'Meetings I actually attended or demonstrably contributed to, with available meeting notes or transcripts; and files I actively created, edited or reviewed. Invitations alone and documents merely shared with me are NOT evidence of work.'),
]


class ReportError(Exception):
    pass


# ---------------------------------------------------------------- utilities

def load_env(path: Path):
    """Minimal KEY=VALUE reader. Never executed as shell; existing environment variables win."""
    if not path.exists():
        return
    for line in path.read_text(encoding='utf-8').splitlines():
        line = line.strip()
        if not line or line.startswith('#') or '=' not in line:
            continue
        key, value = line.split('=', 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in '"\'':
            value = value[1:-1]
        os.environ.setdefault(key.strip(), os.path.expanduser(os.path.expandvars(value)))


def write_atomic(path: Path, content: str, mode=0o600):
    path.parent.mkdir(parents=True, mode=0o700, exist_ok=True)
    fd, temp = tempfile.mkstemp(prefix='.tmp-', dir=path.parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8', newline='') as fh:
            fh.write(content)
        os.chmod(temp, mode)
        os.replace(temp, path)
    finally:
        if os.path.exists(temp):
            os.unlink(temp)


def week_dates(anchor: date):
    if anchor.weekday() > 4:
        anchor -= timedelta(days=anchor.weekday() - 4)
    monday = anchor - timedelta(days=anchor.weekday())
    return monday, monday + timedelta(days=4)


def resolve_anchor(week: str | None, today: date) -> date:
    if not week:
        return today
    if week == 'last':
        return today - timedelta(days=7)
    try:
        return date.fromisoformat(week)
    except ValueError as e:
        raise ReportError('--week must be YYYY-MM-DD or "last".') from e


def clean(s, limit=600):
    return re.sub(r'\s+', ' ', str(s or '')).strip()[:limit]


def keytext(s):
    return re.sub(r'[^a-z0-9]+', ' ', str(s).lower()).strip()


def title_key(s):
    """Compare source titles ignoring reply/forward prefixes (RE:, Re:, FW:, Fwd:, RV:, AW:, WG:)."""
    return keytext(re.sub(r'^(\s*(re|fw|fwd|rv|aw|wg)\s*:\s*)+', '', clean(s, 300), flags=re.I))


def normalize_url(url):
    """Canonical form for comparing links: https only, lowercase host, no fragment, no volatile parameters."""
    p = urlsplit(str(url or '').strip())
    if p.scheme != 'https' or not p.netloc:
        return None
    query = urlencode([(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True)
                       if k.lower() not in VOLATILE_PARAMS])
    return urlunsplit((p.scheme, p.netloc.lower(), p.path.rstrip('/'), query, ''))


def is_m365_url(url):
    host = urlsplit(str(url or '')).netloc.lower()
    return any(host == h or (h.startswith('.') and host.endswith(h)) for h in M365_HOSTS)


# ---------------------------------------------------------------- Work IQ CLI

def parse_cli_output(stdout: str) -> dict:
    """The CLI may print warnings (e.g. the Graph proxy fallback) before the JSON object."""
    decoder = json.JSONDecoder()
    i = stdout.find('{')
    while i >= 0:
        try:
            obj, _ = decoder.raw_decode(stdout[i:])
            if isinstance(obj, dict) and 'response' in obj:
                return obj
        except json.JSONDecodeError:
            pass
        i = stdout.find('{', i + 1)
    raise ReportError('Work IQ CLI output contained no JSON response. Run the same command by hand to see why.')


def workiq_ask(question: str, cli: list[str], account: str | None, timeout: int) -> dict:
    # Only the read-only "ask" subcommand is ever invoked; the CLI's write commands are never used.
    argv = [*cli, 'ask', '--json', '--no-streaming']
    if account:
        argv += ['--account', account]
    argv += ['-q', question]
    try:
        proc = subprocess.run(argv, capture_output=True, text=True, encoding='utf-8', timeout=timeout)
    except FileNotFoundError as e:
        raise ReportError(f'Cannot run "{cli[0]}". Install Node.js (for npx) or set WORKIQ_CLI.') from e
    except subprocess.TimeoutExpired as e:
        raise ReportError(f'Work IQ CLI timed out after {timeout}s. Try --per-day.') from e
    if proc.returncode != 0:
        tail = clean((proc.stderr or proc.stdout)[-400:], 400)
        raise ReportError(f'Work IQ CLI exited with code {proc.returncode}: {tail}')
    return parse_cli_output(proc.stdout)


def strip_markup(text: str) -> str:
    text = re.sub('\ue200.*?\ue201', '', text, flags=re.S)        # inline citation markers
    return re.sub(r'</?[A-Z][A-Za-z]{1,20}>', '', text)             # <Event>, <Person>, <File> entity tags


def parse_json_text(text):
    text = strip_markup(text).strip()
    if text.startswith('```'):
        text = re.sub(r'^```(?:json)?\s*', '', text, flags=re.I)
        text = re.sub(r'\s*```\s*$', '', text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        i = text.find('{')
        if i < 0:
            raise ReportError('Work IQ did not answer with JSON. No report generated.')
        try:
            obj, _ = json.JSONDecoder().raw_decode(text[i:])
            return obj
        except json.JSONDecodeError as e:
            raise ReportError('Could not parse the JSON in the Work IQ answer; no report generated.') from e


def extract_answer(cli_obj):
    """Return (payload, citations). Citations come from the service, not from the model's text."""
    if not isinstance(cli_obj, dict):
        raise ReportError('Unexpected Work IQ CLI output shape.')
    if cli_obj.get('isError'):
        raise ReportError('Work IQ reported an error: ' + clean(cli_obj.get('response'), 300))
    text = cli_obj.get('response')
    if not isinstance(text, str) or not text.strip():
        parts = [p.get('text', '') for a in cli_obj.get('artifacts') or [] for p in a.get('parts') or []
                 if isinstance(p, dict)]
        text = '\n'.join(t for t in parts if isinstance(t, str))
    if not text.strip():
        raise ReportError('Work IQ returned an empty answer; no report generated.')
    by_url, by_title = {}, {}
    for c in cli_obj.get('citations') or []:
        if not isinstance(c, dict):
            continue
        url = c.get('seeMoreWebUrl')
        key = normalize_url(url)
        if not key or urlsplit(key).path.startswith('/search'):   # person lookups are not evidence
            continue
        title = clean(c.get('providerDisplayName'), 200)
        entry = {'url': url, 'title': title}
        by_url.setdefault(key, entry)
        if title and not re.fullmatch(r'Source \d+', title):
            by_title.setdefault(title_key(title), entry)
    return parse_json_text(text), {'by_url': by_url, 'by_title': by_title}


# ---------------------------------------------------------------- evidence

def verify_source(obj, citations):
    """Return (verification, url, citation_title) or None. 'cited' = backed by a service citation."""
    url = obj.get('source_url', '')
    key = normalize_url(url)
    if key and key in citations['by_url']:
        c = citations['by_url'][key]
        return 'cited', c['url'], c['title']
    tkey = title_key(obj.get('source_title'))
    if tkey and tkey in citations['by_title']:
        c = citations['by_title'][tkey]
        return 'cited', (url if key and is_m365_url(url) else c['url']), c['title']
    if key and is_m365_url(url):
        return 'uncited', url, ''
    return None


def load_items(payload, citations, start: date, end: date):
    if not isinstance(payload, dict) or not isinstance(payload.get('evidence'), list):
        raise ReportError('Work IQ answer is missing the "evidence" array; no report generated.')
    items = []
    dropped = defaultdict(int)
    for obj in payload['evidence']:
        if not isinstance(obj, dict):
            dropped['malformed'] += 1
            continue
        try:
            d = date.fromisoformat(str(obj.get('source_date', '')))
        except (ValueError, TypeError):
            dropped['bad_source_date'] += 1
            continue
        if not start <= d <= end:
            dropped['outside_range'] += 1
            continue
        typ = clean(obj.get('source_type')).lower()
        part = clean(obj.get('participation')).lower()
        if typ not in SOURCE_TYPES or part not in PARTICIPATION:
            dropped['passive_or_invalid'] += 1
            continue
        source = verify_source(obj, citations)
        if not source:
            dropped['no_m365_source'] += 1
            continue
        verification, url, cite_title = source
        project = clean(obj.get('project'), 100)
        activity = clean(obj.get('activity'))
        if project.startswith(('=', '+', '-', '@')):
            dropped['unsafe_project_name'] += 1
            continue
        if not project or not activity:
            dropped['missing_work'] += 1
            continue
        intensity = clean(obj.get('intensity')).lower()
        if intensity not in INTENSITIES:
            intensity = 'review'
        status = clean(obj.get('status')).lower()
        if status not in STATUSES:
            status = 'unknown'
        items.append({
            'project': project, 'activity': activity, 'source_date': d.isoformat(),
            'source_type': typ, 'source_title': clean(obj.get('source_title')) or cite_title,
            'source_url': url, 'verification': verification, 'participation': part,
            'intensity': intensity, 'status': status,
            'follow_up': clean(obj.get('follow_up')), 'owner': clean(obj.get('owner'), 100),
            'due_date': clean(obj.get('due_date'), 60),
        })
    return items, dict(dropped)


def deduplicate(items):
    """Drop identical project+source+activity; distinct actions on the same source stay separate."""
    unique = {}
    for item in items:
        k = (keytext(item['project']), normalize_url(item['source_url']), keytext(item['activity']))
        if k in unique and unique[k]['verification'] != 'cited' and item['verification'] == 'cited':
            unique[k] = item
        unique.setdefault(k, item)
    return list(unique.values())


def allocate(weights):
    """Largest remainder, 1% floor for each project. Sum always 100."""
    if not weights:
        raise ReportError('No valid evidence; refusing to generate an empty report.')
    if len(weights) > 100:
        raise ReportError('More than 100 projects: cannot allocate integer percentages.')
    total = sum(weights.values())
    if total <= 0:
        raise ReportError('Nonpositive weight total')
    remaining = 100 - len(weights)
    raw = {k: remaining * v / total for k, v in weights.items()}
    result = {k: 1 + math.floor(raw[k]) for k in weights}
    spare = 100 - sum(result.values())
    for name in sorted(weights, key=lambda k: (-(raw[k] - math.floor(raw[k])), k))[:spare]:
        result[name] += 1
    return result


def aggregate(items):
    groups = defaultdict(list)
    for it in items:
        groups[it['project']].append(it)
    # Many messages on one day are evidence of work, not of independent hours: cap each project/day.
    weights, confidence = {}, {}
    for project, group in groups.items():
        days = defaultdict(float)
        for e in group:
            factor = 1.0 if e['participation'] == 'active_contribution' else 0.7
            if e['verification'] != 'cited':
                factor *= UNCITED_WEIGHT
            days[e['source_date']] += INTENSITIES[e['intensity']] * factor
        weights[project] = sum(min(8.0, x) for x in days.values())
        cited = [e for e in group if e['verification'] == 'cited']
        types = {e['source_type'] for e in cited}
        # Confidence describes source corroboration, NOT accuracy of time.
        confidence[project] = ('high' if len(types) >= 2 and len(cited) >= 3
                               else 'medium' if len(cited) >= 2 else 'low')
    return groups, allocate(weights), confidence


def prompt(scope, start, end, identity, tz):
    period = f'on {start}' if start == end else f'from {start} through {end}'
    return f'''Investigate MY actual work {period}, timezone {tz}. I am {identity}.
Source focus: {scope}. Return only a JSON object with one key "evidence", an array of individual substantive work actions directly attributable to ME, not passive awareness. Use ONLY Microsoft 365 evidence from that period. Do not extrapolate time spent or invent accomplishments. Avoid counting the same work twice when it appears in several threads. For each entry supply:
{{"project":"stable project/workstream name", "activity":"precise, verifiable action I took", "source_date":"YYYY-MM-DD date of the source", "source_type":"email|teams|meeting|file", "source_title":"title exactly as displayed in your references", "source_url":"link to that email, Teams message, meeting or file, or empty", "participation":"active_contribution|active_coordination", "intensity":"implementation|investigation|review|coordination|administration", "status":"completed|in_progress|blocked|unknown", "follow_up":"only an explicit open action, otherwise empty", "owner":"explicit owner or empty", "due_date":"explicit due date or empty"}}.
Work means personally implemented, investigated, reviewed, documented, responded substantively, or coordinated. Emails sent by me or personally addressed to me count only IF they document real involvement. A received email alone, CC, group notifications, monitoring alerts, automated email, a mere invitation, or a document merely shared with me does not demonstrate work. Do not claim attendance from an invitation. Be thorough: list EVERY distinct qualifying action you found in your sources, one entry per action. For source_title, copy the title EXACTLY as it is displayed in your references (for example the email subject including any "RE:", the meeting name, the file name, the Teams channel name, or for a Teams chat the reference label such as "Name in chat"). For source_url, give the link if you have it; if you do not have the link, leave it empty but still include the entry with its exact source_title. Keep activities distinct, grounded and concise. Sources outside the period are not allowed. Do NOT use web search. Return valid JSON only, no Markdown, no tables.'''


def build_queries(start: date, end: date, per_day: bool):
    if not per_day:
        return [(name, scope, start, end) for name, scope in QUERIES]
    days = [start + timedelta(days=i) for i in range((end - start).days + 1)]
    return [(f'{name} {d}', scope, d, d) for d in days for name, scope in QUERIES]


def grouping_prompt(labels: dict, known: list[str]):
    lines = '\n'.join(f'- {json.dumps(label, ensure_ascii=False)}: e.g. {json.dumps(example, ensure_ascii=False)}'
                      for label, example in sorted(labels.items()))
    preferred = ('My usual workstream names are: ' + json.dumps(known, ensure_ascii=False)
                 + '. Use one of these whenever a label belongs to it; create a new name only when none fits.\n') if known else ''
    return f'''Below are project labels extracted from one week of my work, each with an example activity.
Several labels describe the SAME workstream with different wording. Merge them into a small set of clear, stable workstream names (usually 5 to 12), grouping by the underlying project or service rather than by individual task. Do not merge genuinely unrelated work just to reduce the count.
{preferred}Labels:
{lines}
Do not search anything; use only this list. Return only a JSON object {{"mapping": {{"<label exactly as given>": "<workstream name>", ...}}}} with every label above as a key. Valid JSON only, no Markdown.'''


def load_workstreams(path: Path = APP_DIR / 'workstreams.txt') -> list[str]:
    if not path.exists():
        return []
    return [clean(line, 100) for line in path.read_text(encoding='utf-8').splitlines()
            if line.strip() and not line.lstrip().startswith('#')]


def parse_grouping(cli_obj, labels) -> dict:
    payload, _ = extract_answer(cli_obj)
    raw = payload.get('mapping') if isinstance(payload, dict) else None
    if not isinstance(raw, dict):
        raise ReportError('Work IQ grouping answer has no "mapping" object.')
    by_key = {keytext(k): clean(v, 100) for k, v in raw.items() if isinstance(v, str)}
    mapping = {}
    for label in labels:
        target = by_key.get(keytext(label)) or label
        mapping[label] = label if target.startswith(('=', '+', '-', '@')) else target
    return mapping


def apply_grouping(items, mapping):
    for it in items:
        it['label'] = it['project']
        it['project'] = mapping.get(it['project'], it['project'])
    return items


# ---------------------------------------------------------------- allocation CSV

def read_csv_rows(path: Path):
    """Accepts files re-saved by Excel/LibreOffice: UTF-8 BOM and ';' or tab delimiters."""
    text = path.read_text(encoding='utf-8-sig')
    first = text.splitlines()[0] if text else ''
    try:
        dialect = csv.Sniffer().sniff(first, delimiters=',;\t')
    except csv.Error:
        dialect = csv.excel
    reader = csv.DictReader(io.StringIO(text), dialect=dialect)
    fields = [f.strip() for f in reader.fieldnames or []]
    rows = [{(k or '').strip(): (v or '').strip() if isinstance(v, str) else '' for k, v in row.items()}
            for row in reader]
    return fields, [r for r in rows if any(r.values())]


def csv_content(groups, suggested, confidences, existing=None, delimiter=','):
    out = io.StringIO()
    wr = csv.DictWriter(out, fieldnames=COLUMNS, delimiter=delimiter)
    wr.writeheader()
    for project in sorted(groups, key=lambda p: (-suggested[p], p)):
        wr.writerow(dict(project=project, suggested_percent=suggested[project],
                         percent=(existing or {}).get(project, ''),
                         confidence=confidences[project], evidence_count=len(groups[project])))
    return out.getvalue()


def read_allocations(path, expected_projects):
    fields, rows = read_csv_rows(path)
    if 'final_percent' in fields and 'percent' not in fields:      # files written by older versions
        fields = ['percent' if f == 'final_percent' else f for f in fields]
        rows = [{('percent' if k == 'final_percent' else k): v for k, v in r.items()} for r in rows]
    if not set(COLUMNS).issubset(fields):
        raise ReportError(f'allocation.csv must keep the columns: {", ".join(COLUMNS)}.')
    names = [r['project'] for r in rows]
    if len(names) != len(set(names)) or set(names) != set(expected_projects):
        raise ReportError('allocation.csv workstreams must match the report exactly (no renames, duplicates or missing rows).')
    allocations = {}
    for row in rows:
        s = row['percent'] or row['suggested_percent']
        m = re.fullmatch(r'(\d+)\s*%?', s)
        if not m:
            raise ReportError(f'Percentage for "{row["project"]}" must be a whole number, got "{s}".')
        value = int(m.group(1))
        if value > 100:
            raise ReportError('Percentages must range from 0 to 100.')
        allocations[row['project']] = value
    total = sum(allocations.values())
    if total != 100:
        raise ReportError(f'Percentages in allocation.csv sum to {total}%, not 100%. Fix them and run --recalc.')
    return allocations


def hours_settings(workdays_override=None):
    """(hours per day, workdays) from WORKIQ_HOURS_PER_DAY / WORKIQ_WORKDAYS, or None if hours are not configured."""
    raw = os.getenv('WORKIQ_HOURS_PER_DAY', '').strip().replace(',', '.')
    if not raw:
        return None
    try:
        per_day = float(raw)
        workdays = float(workdays_override if workdays_override is not None
                         else os.getenv('WORKIQ_WORKDAYS', '5').replace(',', '.'))
    except ValueError as e:
        raise ReportError('WORKIQ_HOURS_PER_DAY and WORKIQ_WORKDAYS must be numbers, e.g. 7.5 and 5.') from e
    if not 0 < per_day <= 24 or not 0 < workdays <= 7:
        raise ReportError('Hours per day must be in (0, 24] and working days in (0, 7].')
    return per_day, workdays


def allocate_hours(allocations, total_hours, step=0.25):
    """Split total hours by percentage in quarter-hour steps; the parts always add up to the total."""
    units = round(total_hours / step)
    raw = {k: units * v / 100 for k, v in allocations.items()}
    result = {k: math.floor(x) for k, x in raw.items()}
    for k in sorted(raw, key=lambda k: (-(raw[k] - result[k]), k))[:units - sum(result.values())]:
        result[k] += 1
    return {k: v * step for k, v in result.items()}


def fmt_hours(h):
    return f'{h:g} h'


# ---------------------------------------------------------------- rendering

def md_escape(s):
    return (clean(s, 1000).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            .replace('|', '\\|').replace('[', '\\[').replace(']', '\\]').replace('*', '\\*'))


def md_link(url):
    return str(url).replace(' ', '%20').replace('(', '%28').replace(')', '%29')


def render(data):
    allocations, hours = data['allocations'], data.get('hours')
    groups = defaultdict(list)
    for item in data['evidence']:
        groups[item['project']].append(item)
    ordered = sorted(groups, key=lambda x: (-allocations[x], x))
    share = (lambda p: f'{allocations[p]}%, {fmt_hours(hours[p])}') if hours else (lambda p: f'{allocations[p]}%')
    basis = (f' Hours assume {data["hours_per_day"]:g} h/day over {data["workdays"]:g} working days '
             f'({fmt_hours(data["total_hours"])}).') if hours else ''
    common = (f'# Weekly work report: {data["week_start"]} to {data["week_end"]}\n\n'
              f'{md_escape(data["identity"])} · Generated {data["generated_at"]} · Timezone: {data["timezone"]}\n\n'
              'Allocation is an estimate of relative effort based on Microsoft 365 activity.' + basis + '\n\n')
    if hours:
        table = '| Workstream | Share | Hours | Evidence confidence | Actions |\n|---|---:|---:|---|---:|\n'
        for p in ordered:
            table += f'| {md_escape(p)} | {allocations[p]}% | {hours[p]:g} | {data["confidence"][p]} | {len(groups[p])} |\n'
        table += f'| **Total** | **100%** | **{data["total_hours"]:g}** | | |\n'
    else:
        table = '| Workstream | Share | Evidence confidence | Actions |\n|---|---:|---|---:|\n'
        for p in ordered:
            table += f'| {md_escape(p)} | {allocations[p]}% | {data["confidence"][p]} | {len(groups[p])} |\n'
        table += '| **Total** | **100%** | | |\n'
    detailed = common + '## Allocation\n\n' + table + '\n## Activities and evidence\n\n'
    summary = common + '## Timesheet\n\n' + table + '\n'
    for p in ordered:
        actions = list(dict.fromkeys(e['activity'] for e in groups[p]))
        summary += f'- **{md_escape(p)} ({share(p)}):** ' + ' '.join(md_escape(x).rstrip('.') + '.' for x in actions[:3]) + '\n'
        detailed += f'### {md_escape(p)} ({share(p)})\n\n'
        for e in sorted(groups[p], key=lambda it: (it['source_date'], it['activity'])):
            title = md_escape(e['source_title'] or e['source_type'])
            mark = '' if e['verification'] == 'cited' else ' *(Uncited link.)*'
            label = e.get('label', p)
            prefix = f'*{md_escape(label)}:* ' if label != p else ''
            detailed += (f'- {e["source_date"]}: {prefix}{md_escape(e["activity"])} '
                         f'({e["participation"].replace("_", " ")}, {e["intensity"]}; '
                         f'[{title}]({md_link(e["source_url"])}), {e["source_type"]}).')
            if e['status'] != 'unknown':
                detailed += f' Status: {e["status"].replace("_", " ")}.'
            detailed += mark + '\n'
        detailed += '\n'
    followups = {}
    for e in data['evidence']:
        if e['follow_up']:
            followups.setdefault((e['project'], e['follow_up'].lower()), e)
    if followups:
        detailed += '## Open follow-ups\n\n'
        for e in followups.values():
            extra = '; '.join(x for x in (f'owner: {md_escape(e["owner"])}' if e['owner'] else '',
                                          f'due: {md_escape(e["due_date"])}' if e['due_date'] else '') if x)
            detailed += (f'- **{md_escape(e["project"])}:** {md_escape(e["follow_up"])}'
                         + (f' ({extra})' if extra else '') + f' ([source]({md_link(e["source_url"])})).\n')
    if data.get('comparison'):
        detailed += '\n## Compared with the previous week\n\n' + data['comparison'] + '\n'
    uncited = sum(1 for e in data['evidence'] if e['verification'] != 'cited')
    detailed += (f'\n## Evidence notes\n\n'
                 f'{len(data["evidence"])} distinct actions, {uncited} of them with a Microsoft 365 link '
                 f'that Work IQ did not list among its sources (weighted at {int(UNCITED_WEIGHT * 100)}%). '
                 f'Filtered out: {json.dumps(data.get("dropped", {}), sort_keys=True)}. '
                 'Work IQ search is not exhaustive and cannot see offline work; source dates are when messages were sent.\n')
    return detailed, summary


def compare_history(data, base_dir):
    prior = []
    for file in (base_dir / 'weeks').glob('*/report.json'):
        try:
            obj = json.loads(file.read_text(encoding='utf-8'))
            if obj.get('week_end', '') < data['week_start']:
                prior.append(obj)
        except (ValueError, OSError):
            continue
    if not prior:
        return ''
    last = max(prior, key=lambda o: o['week_end'])
    previous = set(last.get('allocations', {}))
    current = {e['project'] for e in data['evidence']}
    return (f'Previous report: {last["week_start"]} to {last["week_end"]}. '
            f'New this week: {", ".join(sorted(current - previous)) or "none"}. '
            f'Continuing: {", ".join(sorted(current & previous)) or "none"}. '
            f'Previously listed but not evidenced this week: {", ".join(sorted(previous - current)) or "none"}. '
            'Absence of evidence is not proof that work stopped.')


# ---------------------------------------------------------------- commands

def system_timezone():
    """IANA name of the machine's timezone (Linux/macOS/WSL), or UTC if it cannot be determined."""
    if os.getenv('TZ'):
        return os.environ['TZ'].lstrip(':')
    try:
        return Path('/etc/timezone').read_text(encoding='utf-8').strip()
    except OSError:
        pass
    try:
        return os.readlink('/etc/localtime').split('zoneinfo/')[-1]
    except OSError:
        return 'UTC'


def timezone_now():
    tz = os.getenv('WORKIQ_TIMEZONE') or system_timezone()
    try:
        return tz, datetime.now(ZoneInfo(tz))
    except (KeyError, ValueError) as e:
        raise ReportError(f'Invalid IANA timezone: {tz}') from e


def generate(args):
    tz, now = timezone_now()
    start, end = week_dates(resolve_anchor(args.week, now.date()))
    if start > now.date():
        raise ReportError('Cannot generate reports for future weeks.')
    root = args.data_dir / 'weeks' / start.isoformat()
    if (root / 'report.json').exists() and not args.force:
        raise ReportError('A report for this week already exists. Use --recalc to apply allocation.csv edits, '
                          'or --force to query Work IQ again (your percent edits are kept).')
    identity = os.getenv('WORKIQ_REPORT_USER') or 'the signed-in user'
    queries = build_queries(start, min(end, now.date()), args.per_day)
    if args.fixture:
        responses = json.loads(args.fixture.read_text(encoding='utf-8'))
        if not isinstance(responses, list) or len(responses) != len(queries):
            raise ReportError(f'Fixture must be a JSON array of {len(queries)} Work IQ CLI outputs.')
    else:
        cli = shlex.split(os.getenv('WORKIQ_CLI', DEFAULT_CLI))
        account = os.getenv('WORKIQ_ACCOUNT') or None
        responses = []
        for name, scope, q_start, q_end in queries:
            print(f'Asking Work IQ: {name}...', flush=True)
            responses.append(workiq_ask(prompt(scope, q_start, q_end, identity, tz), cli, account, args.timeout))
        # Keep the raw answers so a parsing problem can be fixed and re-run with --fixture, without new paid calls.
        write_atomic(root / 'raw.json', json.dumps(responses, ensure_ascii=False, indent=2) + '\n')
    collected, dropped = [], defaultdict(int)
    for (name, _, q_start, q_end), response in zip(queries, responses):
        try:
            payload, citations = extract_answer(response)
        except ReportError as e:
            raise ReportError(f'{name}: {e}') from e
        items, filtered = load_items(payload, citations, q_start, q_end)
        collected.extend(items)
        for k, v in filtered.items():
            dropped[k] += v
    if not collected:
        raise ReportError(f'No source-backed active work found (filtered: {dict(dropped)}). '
                          f'Raw answers are in {root / "raw.json"}.')
    labels = {}
    for it in collected:
        labels.setdefault(it['project'], it['activity'][:160])
    grouping_path = root / 'grouping.json'
    if args.no_group:
        mapping = {label: label for label in labels}
    elif grouping_path.exists() and not args.regroup and set(labels) <= set(json.loads(grouping_path.read_text(encoding='utf-8'))):
        mapping = json.loads(grouping_path.read_text(encoding='utf-8'))
    elif args.fixture and not args.regroup:
        mapping = {label: label for label in labels}
    else:
        print(f'Asking Work IQ: group {len(labels)} project labels into workstreams...', flush=True)
        cli = shlex.split(os.getenv('WORKIQ_CLI', DEFAULT_CLI))
        answer = workiq_ask(grouping_prompt(labels, load_workstreams()), cli,
                            os.getenv('WORKIQ_ACCOUNT') or None, args.timeout)
        mapping = parse_grouping(answer, labels)
        write_atomic(grouping_path, json.dumps(mapping, ensure_ascii=False, indent=2, sort_keys=True) + '\n')
    items = deduplicate(apply_grouping(collected, mapping))
    dropped['duplicates'] += len(collected) - len(items)
    if not items:
        raise ReportError(f'No source-backed active work found (filtered: {dict(dropped)}). '
                          f'Raw answers are in {root / "raw.json"}.')
    groups, suggested, confidences = aggregate(items)
    csvpath = root / 'allocation.csv'
    previous = {}
    if csvpath.exists():
        fields, rows = read_csv_rows(csvpath)
        column = 'percent' if 'percent' in fields else 'final_percent'
        previous = {r['project']: r.get(column, '') for r in rows if r.get(column)}
    data = {
        'week_start': start.isoformat(), 'week_end': end.isoformat(),
        'generated_at': now.isoformat(timespec='seconds'), 'timezone': tz, 'identity': identity,
        'evidence': items, 'confidence': confidences, 'suggested_allocations': suggested,
        'dropped': dict(dropped),
    }
    data['comparison'] = compare_history(data, args.data_dir)
    delimiter = os.getenv('WORKIQ_CSV_DELIMITER', ',')[:1] or ','
    write_atomic(csvpath, csv_content(groups, suggested, confidences, previous, delimiter))
    try:
        allocations = read_allocations(csvpath, groups) if previous else suggested
    except ReportError as e:
        print(f'Note: kept edits in allocation.csv are not usable yet ({e}); using suggested percentages.', file=sys.stderr)
        allocations = suggested
    publish(root, data, allocations, args.workdays)


def publish(root, data, allocations, workdays_override=None):
    """Add allocations and hours to the data and write report.json, detailed.md and timesheet.md."""
    data['allocations'] = allocations
    for key in ('hours', 'hours_per_day', 'workdays', 'total_hours'):
        data.pop(key, None)
    settings = hours_settings(workdays_override)
    if settings:
        per_day, workdays = settings
        data.update(hours_per_day=per_day, workdays=workdays, total_hours=per_day * workdays,
                    hours=allocate_hours(allocations, per_day * workdays))
    detailed, summary = render(data)
    # Written only after every query and validation succeeded: never a partial report.
    write_atomic(root / 'report.json', json.dumps(data, ensure_ascii=False, indent=2) + '\n')
    write_atomic(root / 'detailed.md', detailed)
    write_atomic(root / 'timesheet.md', summary)
    print(f'Reports written to {root} (timesheet.md, detailed.md). '
          f'To change the split, edit "percent" in allocation.csv and run with --recalc --week {data["week_start"]}.')


def recalc(args):
    _, now = timezone_now()
    start, _ = week_dates(resolve_anchor(args.week, now.date()))
    root = args.data_dir / 'weeks' / start.isoformat()
    path = root / 'report.json'
    if not path.exists():
        raise ReportError(f'No report found at {path}. Generate it first.')
    data = json.loads(path.read_text(encoding='utf-8'))
    allocations = read_allocations(root / 'allocation.csv', {i['project'] for i in data['evidence']})
    publish(root, data, allocations, args.workdays)


def main(argv=None):
    load_env(APP_DIR / '.env')
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--data-dir', type=Path,
                   default=Path(os.getenv('WORKIQ_DATA_DIR') or APP_DIR / 'reports'))
    p.add_argument('--week', help='"last", or any YYYY-MM-DD inside the target Monday-Friday (weekend means the week just ended)')
    p.add_argument('--recalc', action='store_true', help='Re-render the reports after editing allocation.csv (no Work IQ queries)')
    p.add_argument('--force', action='store_true', help='Query Work IQ again for a week that already has a report, keeping percent edits')
    p.add_argument('--days', dest='workdays', type=float, help='Working days in this week for the hours (default WORKIQ_WORKDAYS or 5)')
    p.add_argument('--per-day', action='store_true', help='One query per source per day (16 calls instead of 4): more complete, costs more')
    p.add_argument('--regroup', action='store_true', help='Ask Work IQ again to merge project labels into workstreams')
    p.add_argument('--no-group', action='store_true', help='Keep the raw project labels (no grouping call)')
    p.add_argument('--timeout', type=int, default=600, help='Seconds to wait for each Work IQ answer')
    p.add_argument('--fixture', type=Path, help='JSON array of saved CLI outputs (e.g. a week\'s raw.json) instead of calling Work IQ')
    args = p.parse_args(argv)
    if args.fixture and args.recalc:
        p.error('--fixture cannot be combined with --recalc')
    os.umask(0o077)
    try:
        args.data_dir.mkdir(parents=True, mode=0o700, exist_ok=True)
        recalc(args) if args.recalc else generate(args)
    except (ReportError, ValueError, OSError) as e:
        print('ERROR: ' + str(e), file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
