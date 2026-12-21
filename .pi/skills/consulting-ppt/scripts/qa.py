"""Run PPTX audit, package validation and desktop render in one read-only workflow."""
import argparse
from collections import Counter
import json
from pathlib import Path
import shutil
import subprocess
import sys
from uuid import uuid4
from zipfile import ZipFile

from visual_gate import STATUSES, digest, finalize

from audit_pptx import Audit, template_notes
from PIL import Image

ROOT = Path(__file__).resolve().parent
VALIDATE = ROOT.parents[1] / 'pptx/scripts/office/validate.py'


def run_command(cmd, log, timeout):
    print('$', cmd, file=log, flush=True)
    result = subprocess.run(cmd, stdout=log, stderr=log, timeout=timeout, check=False)
    return result.returncode


def qa(args, log):
    counts, examples = Counter(), []
    result = {'checks': {}, 'findings': examples, 'visual_review_required': True,
              'chart_edit_in_desktop_verified': False, 'run_id': uuid4().hex,
              'candidate_sha256': digest(args.pptx), 'renders': {}, 'require_wps': args.require_wps}
    if args.template:
        result['template'] = {'path': str(args.template.resolve()), 'sha256': digest(args.template)}

    def finding(status, location, msg):
        counts[status] += 1
        print(f'{status} {location}: {msg}', file=log)
        if len(examples) < 8:
            examples.append({'status': status, 'location': str(location)[:120], 'message': str(msg)[:200]})
        elif status == 'FAIL' and all(x['status'] != 'FAIL' for x in examples):
            examples[-1] = {'status': status, 'location': str(location)[:120], 'message': str(msg)[:200]}

    class LoggedAudit(Audit):
        def report(self, status, location, message):
            self.bad += status == 'FAIL'
            self.unverified += status == 'UNVERIFIED'
            finding(status, location, message)

    plan = {}
    plan_ready = True
    try:
        if args.plan:
            plan = json.loads(args.plan.read_text(encoding='utf-8-sig'))
        if not isinstance(plan, dict) or not isinstance(plan.get('checks', []), list):
            raise ValueError('plan must be an object with a checks array')
        if args.source:
            plan['source'] = str(args.source.resolve(strict=True))
        markers = [*args.marker, *plan.get('markers', [])]
        if any(not isinstance(m, str) or not m.strip() for m in markers):
            raise ValueError('residue markers must be non-empty text')
    except Exception as exc:
        finding('UNVERIFIED', 'audit plan', exc)
        markers, plan_ready = args.marker, False

    try:
        with ZipFile(args.pptx) as z:
            audit = LoggedAudit(z)
            audit.residue(markers, template_notes(args.template))
            if not markers:
                finding('UNVERIFIED', 'residue', 'no legacy markers supplied; inventory only')
            audit.charts(plan.get('chart_parts') if plan_ready else None)
            if plan_ready and plan.get('chart_parts') is not None:
                import re
                all_charts = {n for n in audit.names if re.fullmatch(r'ppt/charts/chart[^/]*\.xml', n)}
                excluded = all_charts - set(plan['chart_parts'])
                if excluded:
                    finding('REVIEW', 'charts', f'{len(excluded)} chart parts excluded by plan: {sorted(excluded)}')
            result['checks']['cache_vs_workbook_comparisons'] = audit.compared
            before = audit.compared
            if plan_ready and plan.get('source') and any('metric' in c and 'literal' not in c for c in plan.get('checks', [])):
                audit.plan(plan)
            else:
                finding('UNVERIFIED', 'source', 'no source-to-slide numeric checks; provide source and plan')
                if plan_ready and isinstance(plan, dict):
                    audit.plan(dict(plan, checks=[c for c in plan.get('checks', []) if 'literal' in c]))
            result['checks']['plan_comparisons'] = audit.compared - before
    except Exception as exc:
        finding('UNVERIFIED', 'package audit', f'{type(exc).__name__}: {exc}')

    try:
        command = [sys.executable, '-X', 'utf8', str(VALIDATE), str(args.pptx.resolve())]
        if args.template:
            command.extend(['--original', str(args.template.resolve())])
        rc = run_command(command, log, args.timeout)
        result['checks']['validator_exit'] = rc
        if rc:
            finding('FAIL' if rc == 1 else 'UNVERIFIED', 'package validator', f'exit {rc}; inspect qa.log for diagnostics')
    except (OSError, subprocess.TimeoutExpired) as exc:
        finding('UNVERIFIED', 'package validator', exc)

    powershell = shutil.which('powershell.exe') if sys.platform == 'win32' else None
    if args.no_render or not powershell:
        finding('UNVERIFIED', 'render', 'desktop rendering explicitly skipped' if args.no_render else 'Windows PowerPoint rendering unavailable')
    else:
        for engine in ('powerpoint', 'wps') if args.require_wps else ('powerpoint',):
            evidence = {}
            try:
                for role, deck in (('candidate', args.pptx), ('template', args.template)):
                    if deck is None:
                        continue
                    render_dir = args.artifacts / 'render' / engine / role
                    render_dir.mkdir(parents=True)
                    rc = run_command([powershell, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
                                      '-File', str(ROOT / 'render_qa.ps1'), str(deck.resolve()),
                                      str(render_dir.resolve()), engine], log, args.timeout)
                    if rc:
                        raise RuntimeError(f'{engine} exited {rc}; see qa.log for diagnostics')
                    render = json.loads((render_dir / 'render.json').read_text(encoding='utf-8-sig'))
                    with ZipFile(deck) as z:
                        expected = len(Audit(z).slides)
                    if not expected or render['slides'] != expected or render['engine'] != engine:
                        raise RuntimeError(f'{engine}: unexpected engine or page count (expected {expected} slides)')
                    evidence['version'] = render['version']
                    evidence[role] = []
                    for page in range(1, expected + 1):
                        png = render_dir / f'slide-{page}.png'
                        with Image.open(png) as image:
                            if image.format != 'PNG' or max(image.size) < 1200:
                                raise RuntimeError(f'{png}: expected a full-resolution PNG')
                            if all(lo == hi for lo, hi in image.convert('RGB').getextrema()):
                                finding('REVIEW', f'{engine}/{role}/slide {page}', 'uniform render; confirm intentional blank')
                        evidence[role].append({'page': page, 'path': png.relative_to(args.artifacts).as_posix(),
                                               'sha256': digest(png)})
                    for item in render['findings']:
                        finding('REVIEW', f'{engine}/{role}/slide {item["slide"]}/shape {item["id"]}', item['kind'])
                result['renders'][engine] = evidence
            except (OSError, ValueError, KeyError, RuntimeError, subprocess.TimeoutExpired) as exc:
                finding('UNVERIFIED', f'{engine} render/layout', exc)

    if digest(args.pptx) != result['candidate_sha256'] or (
            args.template and digest(args.template) != result['template']['sha256']):
        finding('UNVERIFIED', 'render provenance', 'candidate or template changed during automatic QA')
    result['checks']['rendered_slides'] = len(result['renders'].get('powerpoint', {}).get('candidate', []))
    result['counts'] = dict(counts)
    result['status'] = 'fail' if counts['FAIL'] else 'incomplete' if counts['UNVERIFIED'] else 'review_required'
    result['log'] = str(args.artifacts / 'qa.log')
    return result, STATUSES[result['status']]


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding='utf-8')
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('pptx', type=Path)
    p.add_argument('--source', type=Path, help='source XLSX override for the audit plan')
    p.add_argument('--template', type=Path)
    p.add_argument('--plan', type=Path)
    p.add_argument('--marker', action='append', default=[])
    p.add_argument('--artifacts', required=True, type=Path, help='new directory for approved local QA artifacts')
    p.add_argument('--timeout', type=int, default=90, help='per validator/render subprocess deadline in seconds')
    p.add_argument('--no-render', action='store_true', help='diagnostic only: report render unverified')
    p.add_argument('--require-wps', action='store_true', help='also require WPS renders and their visual review')
    p.add_argument('--review', metavar='JSON', help='finalize a run with image observations; use - for stdin')
    args = p.parse_args()
    if args.timeout < 1 or any(not x.strip() for x in args.marker):
        p.error('timeout must be positive; markers cannot be blank')
    try:
        manifest = args.artifacts / 'qa-result.json'
        if args.review:
            if args.source or args.template or args.plan or args.marker or args.no_render or args.require_wps:
                p.error('--review uses the existing run; do not repeat automatic QA options')
            run = json.loads(manifest.read_text(encoding='utf-8'))
            review = json.load(sys.stdin) if args.review == '-' else json.loads(Path(args.review).read_text(encoding='utf-8-sig'))
            result, code = finalize(args.pptx, args.artifacts, run, review)
        else:
            args.artifacts.mkdir(exist_ok=False)
            with (args.artifacts / 'qa.log').open('x', encoding='utf-8') as log:
                result, code = qa(args, log)
            with manifest.open('x', encoding='utf-8') as handle:
                json.dump(result, handle, ensure_ascii=False, indent=2)
            result = {**result, 'manifest': str(manifest),
                      'renders': {key: {role: len(images) for role, images in val.items() if role != 'version'}
                                  for key, val in result['renders'].items()}}
        print(json.dumps(result, ensure_ascii=False, separators=(',', ':')))
        return code
    except (OSError, ValueError, TypeError, KeyError) as exc:
        print(json.dumps({'status': 'error', 'error': str(exc)[:250]}, ensure_ascii=False))
        return 2


if __name__ == '__main__':
    sys.exit(main())
