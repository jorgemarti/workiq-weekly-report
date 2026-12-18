import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest
import unittest.mock
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import weekly_report as r

MEET = 'https://teams.microsoft.com/l/meeting/details?eventId=AAMk%3d'
MAIL = 'https://outlook.office.com/mail/id/AAQk1'
FILE = 'https://contoso.sharepoint.com/sites/x/Shared%20Documents/design.docx'
WARNING = 'warn: Microsoft.WorkIQ.WorkIQClientFactory[0]\n      Falling back to Graph proxy.\n\n'


def cli_output(items, citations=None, decorate=False):
    """Shape of `workiq ask --json` (CLI 1.0.x), as observed against a real tenant."""
    cites = citations if citations is not None else [
        {'index': 1, 'attributionType': 1, 'providerDisplayName': 'Source 1', 'seeMoreWebUrl': MEET + '&EntityRepresentationId=abc'},
        {'index': 2, 'attributionType': 0, 'providerDisplayName': 'Platform weekly sync', 'seeMoreWebUrl': MEET},
        {'index': 3, 'attributionType': 0, 'providerDisplayName': 'Budget thread', 'seeMoreWebUrl': MAIL},
        {'index': 4, 'attributionType': 1, 'providerDisplayName': 'Some Person',
         'seeMoreWebUrl': 'https://www.office.com/search?q=Some+Person'},
    ]
    text = json.dumps({'evidence': items})
    if decorate:
        text = '```json\n' + text.replace('Web firewall', '<Event>Web firewall</Event>') + '\n```\n\ue200cite\ue202turn1search9\ue201'
    return {'isError': False, 'response': text, 'conversationId': 'x', 'citations': cites, 'artifacts': []}


def item(project, url, dt='2026-12-17', activity='Investigated issue', **fields):
    return {'project': project, 'activity': activity, 'source_date': dt, 'source_type': 'email',
            'source_title': 'Technical thread', 'source_url': url, 'participation': 'active_contribution',
            'intensity': 'investigation', 'status': 'in_progress', **fields}


WEEK = (date(2026, 12, 14), date(2026, 12, 18))


class ParsingTests(unittest.TestCase):
    def test_weekend_and_last(self):
        self.assertEqual(r.week_dates(date(2026, 12, 20)), WEEK)
        self.assertEqual(r.week_dates(r.resolve_anchor('last', date(2026, 12, 21))), WEEK)

    def test_cli_output_after_warning(self):
        raw = WARNING + json.dumps(cli_output([])) + '\n'
        self.assertIn('citations', r.parse_cli_output(raw))

    def test_markup_and_fence_stripped(self):
        payload, _ = r.extract_answer(cli_output([item('Web firewall', MAIL)], decorate=True))
        self.assertEqual(payload['evidence'][0]['project'], 'Web firewall')

    def test_error_flag(self):
        with self.assertRaisesRegex(r.ReportError, 'reported an error'):
            r.extract_answer({'isError': True, 'response': 'boom'})


class VerificationTests(unittest.TestCase):
    def run_items(self, items, **kw):
        payload, cites = r.extract_answer(cli_output(items, **kw))
        return r.load_items(payload, cites, *WEEK)

    def test_url_match_ignores_entity_param(self):
        kept, _ = self.run_items([item('A', MEET + '&EntityRepresentationId=zzz', source_title='x')])
        self.assertEqual(kept[0]['verification'], 'cited')

    def test_title_match_keeps_better_link(self):
        recap = 'https://teams.microsoft.com/l/meetingrecap?threadId=19%3Ameeting_1'
        kept, _ = self.run_items([item('A', recap, source_title='Platform weekly sync', source_type='meeting')])
        self.assertEqual((kept[0]['verification'], kept[0]['source_url']), ('cited', recap))

    def test_uncited_m365_kept_but_flagged_other_dropped(self):
        kept, dropped = self.run_items([item('A', FILE), item('B', 'https://evil.example/x'),
                                        item('C', 'https://www.office.com/search?q=Some+Person', source_title='Some Person')])
        self.assertEqual([(k['project'], k['verification']) for k in kept], [('A', 'uncited')])
        self.assertEqual(dropped['no_m365_source'], 2)

    def test_passive_and_out_of_range_dropped(self):
        kept, dropped = self.run_items([item('A', MAIL), item('B', MAIL, participation='passive_awareness'),
                                        item('C', MAIL, dt='2026-12-12')])
        self.assertEqual(len(kept), 1)
        self.assertEqual(sum(dropped.values()), 2)

    def test_uncited_weighs_less(self):
        items = [dict(item('A', MAIL), verification='cited'), dict(item('B', FILE), verification='uncited')]
        _, alloc, conf = r.aggregate(items)
        self.assertGreater(alloc['A'], alloc['B'])
        self.assertEqual(sum(alloc.values()), 100)


class AllocationTests(unittest.TestCase):
    def test_integer_allocation_sum(self):
        self.assertEqual(sum(r.allocate({'A': 3, 'B': 3, 'C': 3}).values()), 100)
        self.assertTrue(all(v >= 1 for v in r.allocate({'A': 1, 'B': 900, 'C': 1}).values()))

    def test_excel_spanish_csv_accepted(self):
        with tempfile.TemporaryDirectory() as tmp:
            fp = Path(tmp) / 'alloc.csv'
            fp.write_bytes('\ufeffproject;suggested_percent;percent;confidence;evidence_count\r\n'
                           'A;50;70%;low;1\r\nB;50;30;low;1\r\n;;;;\r\n'.encode('utf-8'))
            self.assertEqual(r.read_allocations(fp, {'A', 'B'}), {'A': 70, 'B': 30})

    def test_old_final_percent_column_still_read(self):
        with tempfile.TemporaryDirectory() as tmp:
            fp = Path(tmp) / 'alloc.csv'
            fp.write_text('project,suggested_percent,final_percent,confidence,evidence_count\nA,50,40,low,1\nB,50,60,low,1\n')
            self.assertEqual(r.read_allocations(fp, {'A', 'B'}), {'A': 40, 'B': 60})

    def test_hours_add_up_in_quarter_hours(self):
        hours = r.allocate_hours({'A': 17, 'B': 17, 'C': 14, 'D': 11, 'E': 41}, 37.5)
        self.assertEqual(sum(hours.values()), 37.5)
        self.assertTrue(all((h * 4).is_integer() for h in hours.values()))
        self.assertEqual(r.allocate_hours({'A': 50, 'B': 50}, 7.5), {'A': 3.75, 'B': 3.75})

    def test_hours_settings(self):
        env = {'WORKIQ_HOURS_PER_DAY': '7,5', 'WORKIQ_WORKDAYS': '5'}
        with unittest.mock.patch.dict(os.environ, env):
            self.assertEqual(r.hours_settings(), (7.5, 5.0))
            self.assertEqual(r.hours_settings(4), (7.5, 4.0))
        with unittest.mock.patch.dict(os.environ, {'WORKIQ_HOURS_PER_DAY': ''}):
            self.assertIsNone(r.hours_settings())
        with unittest.mock.patch.dict(os.environ, {'WORKIQ_HOURS_PER_DAY': 'lots'}):
            with self.assertRaises(r.ReportError):
                r.hours_settings()

    def test_reject_misallocated_percentages(self):
        with tempfile.TemporaryDirectory() as tmp:
            fp = Path(tmp) / 'alloc.csv'
            fp.write_text('project,suggested_percent,percent,confidence,evidence_count\nA,50,60,low,1\nB,50,60,low,1\n')
            with self.assertRaisesRegex(r.ReportError, 'not 100'):
                r.read_allocations(fp, {'A', 'B'})


class GroupingTests(unittest.TestCase):
    def test_mapping_applied_and_unknown_labels_kept(self):
        answer = {'isError': False, 'citations': [], 'response': json.dumps({'mapping': {
            'K8s audit logging': 'Kubernetes logging', 'Kubernetes Security Audit Logging': 'Kubernetes logging',
            'Bad': '=HYPERLINK("x")'}})}
        labels = ['K8s audit logging', 'Kubernetes security audit logging', 'Bad', 'Unmapped']
        mapping = r.parse_grouping(answer, labels)
        self.assertEqual(mapping, {'K8s audit logging': 'Kubernetes logging',
                                   'Kubernetes security audit logging': 'Kubernetes logging',
                                   'Bad': 'Bad', 'Unmapped': 'Unmapped'})
        items = r.apply_grouping([dict(item('K8s audit logging', MAIL), verification='cited')], mapping)
        self.assertEqual((items[0]['project'], items[0]['label']), ('Kubernetes logging', 'K8s audit logging'))

    def test_prompt_lists_known_workstreams(self):
        text = r.grouping_prompt({'A': 'did a'}, ['Web firewall', 'API gateway'])
        self.assertIn('"Web firewall"', text)
        self.assertIn('"A"', text)


class ConfigTests(unittest.TestCase):
    def test_defaults_live_inside_project(self):
        self.assertEqual(r.load_workstreams(Path('/nonexistent/workstreams.txt')), [])
        self.assertTrue(r.system_timezone())


class CliInvocationTests(unittest.TestCase):
    def test_only_read_only_ask_is_invoked(self):
        with tempfile.TemporaryDirectory() as tmp:
            fake = Path(tmp) / 'fake_workiq.py'
            fake.write_text('import json,sys\nprint("warn: noise")\n'
                            'print(json.dumps({"isError": False, "response": json.dumps(sys.argv[1:]), "citations": []}))\n')
            out = r.workiq_ask('hello', [sys.executable, str(fake)], 'me@example.test', 30)
            argv = json.loads(out['response'])
            self.assertEqual(argv[:3], ['ask', '--json', '--no-streaming'])
            self.assertEqual(argv[-2:], ['-q', 'hello'])

    def test_missing_cli_reported(self):
        with self.assertRaisesRegex(r.ReportError, 'Cannot run'):
            r.workiq_ask('x', ['/nonexistent/workiq'], None, 5)


class EndToEndTests(unittest.TestCase):
    def test_report_edit_recalc_with_hours(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            fixture = [cli_output([item('API gateway', MAIL, activity='Deployed test gateway', source_title='Budget thread')]),
                       cli_output([item('Web firewall', MEET, activity='Reviewed ingress rules', source_type='teams')]),
                       cli_output([item('API gateway', FILE, activity='Reviewed design', source_type='file'),
                                   item('IGNORE', 'https://not-m365.test/page')], decorate=True)]
            fp = path / 'fixture.json'
            fp.write_text(json.dumps(fixture), encoding='utf-8')
            env = dict(os.environ, WORKIQ_TIMEZONE='Europe/Madrid', WORKIQ_HOURS_PER_DAY='7.5', WORKIQ_WORKDAYS='5')
            args = [sys.executable, str(Path(r.__file__)), '--data-dir', str(path), '--week', '2026-12-18']
            first = subprocess.run(args + ['--fixture', str(fp)], capture_output=True, text=True, env=env)
            self.assertEqual(first.returncode, 0, first.stderr)
            root = path / 'weeks' / '2026-12-14'
            detailed = (root / 'detailed.md').read_text()
            self.assertIn(MAIL, detailed)
            self.assertIn('Uncited link', detailed)
            self.assertNotIn('IGNORE', detailed)
            self.assertNotIn('DRAFT', detailed)
            self.assertEqual(oct((root / 'report.json').stat().st_mode & 0o777), '0o600')
            report = json.loads((root / 'report.json').read_text())
            self.assertEqual(sum(report['hours'].values()), 37.5)
            self.assertIn('**37.5**', (root / 'timesheet.md').read_text())
            with (root / 'allocation.csv').open(newline='', encoding='utf-8') as fh:
                rows = list(csv.DictReader(fh))
            self.assertEqual(sum(int(row['suggested_percent']) for row in rows), 100)
            for row in rows:
                row['percent'] = '70' if row['project'] == 'API gateway' else '30'
            with (root / 'allocation.csv').open('w', newline='', encoding='utf-8') as fh:
                wr = csv.DictWriter(fh, fieldnames=r.COLUMNS)
                wr.writeheader(); wr.writerows(rows)
            again = subprocess.run(args + ['--fixture', str(fp)], capture_output=True, text=True, env=env)
            self.assertNotEqual(again.returncode, 0)
            self.assertIn('--recalc', again.stderr)
            done = subprocess.run(args + ['--recalc', '--days', '4'], capture_output=True, text=True, env=env)
            self.assertEqual(done.returncode, 0, done.stderr)
            report = json.loads((root / 'report.json').read_text())
            self.assertEqual(report['allocations']['API gateway'], 70)
            self.assertEqual(report['hours'], {'API gateway': 21.0, 'Web firewall': 9.0})
            timesheet = (root / 'timesheet.md').read_text()
            self.assertIn('70%, 21 h', timesheet)
            for name in ('detailed.md', 'timesheet.md'):
                text = (root / name).read_text()
                self.assertNotIn('\u2014', text)
                self.assertNotIn('\u2013', text)
            forced = subprocess.run(args + ['--fixture', str(fp), '--force'], capture_output=True, text=True, env=env)
            self.assertEqual(forced.returncode, 0, forced.stderr)
            self.assertEqual(json.loads((root / 'report.json').read_text())['allocations']['API gateway'], 70)

    def test_no_hours_when_not_configured(self):
        with tempfile.TemporaryDirectory() as tmp:
            fp = Path(tmp) / 'fixture.json'
            fp.write_text(json.dumps([cli_output([item('A', MAIL, source_title='Budget thread')])] * 3), encoding='utf-8')
            env = {k: v for k, v in os.environ.items() if k != 'WORKIQ_HOURS_PER_DAY'}
            env.update(WORKIQ_TIMEZONE='UTC', WORKIQ_HOURS_PER_DAY='')
            res = subprocess.run([sys.executable, str(Path(r.__file__)), '--data-dir', tmp, '--week', '2026-12-18',
                                  '--fixture', str(fp)], capture_output=True, text=True, env=env)
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertNotIn('Hours', (Path(tmp) / 'weeks' / '2026-12-14' / 'timesheet.md').read_text())


class RealSampleTest(unittest.TestCase):
    """Optional: point WORKIQ_SAMPLE at a saved `workiq ask --json` output to check parsing of real data."""

    @unittest.skipUnless(os.getenv('WORKIQ_SAMPLE'), 'WORKIQ_SAMPLE not set')
    def test_real_sample_parses(self):
        obj = r.parse_cli_output(Path(os.environ['WORKIQ_SAMPLE']).read_text(encoding='utf-8'))
        _, cites = r.extract_answer({**obj, 'response': '{"evidence": []}'})
        self.assertTrue(cites['by_url'])


if __name__ == '__main__':
    unittest.main()
