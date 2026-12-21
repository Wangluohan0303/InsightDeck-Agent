"""Bind a manual image review to the exact deck and renders of a QA run."""
import hashlib
from pathlib import Path


STATUSES = {'fail': 1, 'incomplete': 2, 'review_required': 3}


def digest(path):
    with Path(path).open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def finalize(pptx, folder, run, review):
    result = {'status': 'incomplete', 'visual_status': 'unverified',
              'engines': {key: 'unverified' for key in ('powerpoint', 'wps')},
              'issues': []}

    def reject(message, code=2):
        result['reason'] = message
        return result, code

    if run['status'] != 'review_required':
        result['status'] = run['status']
        return reject('Automatic QA did not reach visual review.', STATUSES[run['status']])
    if digest(pptx) != run['candidate_sha256']:
        return reject('PPTX changed since QA; render and review the current file.')
    template = run.get('template')
    if template and digest(template['path']) != template['sha256']:
        return reject('Template changed since QA; repeat the comparison.')
    if not isinstance(review, dict) or review.get('run_id') != run['run_id']:
        return reject('Review must name the current QA run_id.')
    engines = review.get('engines')
    renders = run['renders']
    required = {'powerpoint', 'wps'} if run.get('require_wps') else {'powerpoint'}
    if set(renders) != required or any(not v.get('candidate') or (template and not v.get('template')) for v in renders.values()):
        return reject('QA evidence lacks required candidate or template renders.')
    if not isinstance(engines, dict) or set(engines) != required:
        return reject('Provide separate reviews for exactly the rendered engines.')
    for engine, evidence in renders.items():
        for name in ('candidate', 'template'):
            for artifact in evidence.get(name, []):
                png = folder / artifact['path']
                if not png.is_file() or digest(png) != artifact['sha256']:
                    return reject(f'Changed or missing render: {artifact["path"]}')
        expected = {a['page'] for a in evidence['candidate']}
        template_pages = {a['page'] for a in evidence.get('template', [])}
        pages = engines[engine]
        if not isinstance(pages, list) or any(not isinstance(p, dict) or type(p.get('page')) is not int for p in pages):
            return reject(f'{engine}: expected a list of page review records with integer page numbers.')
        if len(pages) != len(expected) or {p['page'] for p in pages} != expected:
            return reject(f'{engine}: review every page exactly once.')
        engine_failed = False
        for page in pages:
            number = page['page']
            notes = ('whole_page', 'detail')
            if template_pages:
                reference = page.get('template_page')
                if type(reference) is not int or reference not in template_pages:
                    return reject(f'{engine} page {number}: identify a rendered template page.')
                notes += ('comparison',)
            elif page.get('template_page') is not None:
                return reject(f'{engine} page {number}: there is no template render.')
            if any(not isinstance(page.get(key), str) or not page[key].strip() for key in notes):
                return reject(f'{engine} page {number}: record actual whole-page, detail and applicable comparison observations.')
            issues = page.get('issues')
            if not isinstance(issues, list):
                return reject(f'{engine} page {number}: provide issues (empty if none).')
            for issue in issues:
                if (not isinstance(issue, dict)
                    or issue.get('severity') not in ('blocking', 'minor')
                    or issue.get('origin') not in ('inherited', 'introduced', 'worsened', 'unknown')
                    or any(not isinstance(issue.get(key), str) or not issue[key].strip()
                           for key in ('location', 'description'))):
                    return reject(f'{engine} page {number}: invalid issue record.')
                result['issues'].append({**issue, 'engine': engine, 'page': number})
                engine_failed |= issue['severity'] == 'blocking'
        result['engines'][engine] = 'fail' if engine_failed else 'pass'
    if 'fail' in result['engines'].values():
        result.update(status='fail', visual_status='fail')
        return result, 1
    result.update(status='pass', visual_status='pass', candidate_sha256=run['candidate_sha256'], run_id=run['run_id'])
    return result, 0
