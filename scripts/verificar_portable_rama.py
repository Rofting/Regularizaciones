import hashlib
import json
import os
import subprocess
import zipfile
import time
from pathlib import Path

repo = 'repos/Rofting/Regularizaciones'
run_id = 47140662263
revision = '0d40816eaf233968a793172dc0b7587f3dc7f464'

def metadata(path):
    return json.loads(subprocess.check_output(['gh', 'api', f'{repo}/{path}']))

deadline = time.monotonic() + 1200
while True:
    run = metadata(f'actions/runs/{run_id}')
    if run['status'] == 'completed':
        break
    if time.monotonic() >= deadline:
        raise TimeoutError('No ha terminado la compilación oficial de la rama')
    time.sleep(10)
assert run['conclusion'] == 'success' and run['head_sha'] == revision, run['conclusion']
items = metadata(f'actions/runs/{run_id}/artifacts')['artifacts']
[published] = [a for a in items if a['name']=='Regularizaciones-Windows-onedir' and not a['expired']]
artifact_id = published['id']
expected_digest = published['digest']
artifact = metadata(f'actions/artifacts/{artifact_id}')
assert (run['head_sha'], run['head_branch'], run['event'], run['conclusion']) == (revision, 'mejoras/carta-clasica-saldo', 'push', 'success')
assert run['path'] == '.github/workflows/portable-windows.yml', run['path']
assert artifact['workflow_run']['id'] == run_id and artifact['workflow_run']['head_sha'] == revision
assert artifact['name'] == 'Regularizaciones-Windows-onedir' and not artifact['expired']
package = Path(os.environ['RUNNER_TEMP']) / 'main.zip'
with package.open('wb') as stream:
    subprocess.run(['gh', 'api', f'{repo}/actions/artifacts/{artifact_id}/zip'], stdout=stream, check=True)
with package.open('rb') as stream:
    digest = 'sha256:' + hashlib.file_digest(stream, 'sha256').hexdigest()
assert digest == artifact['digest'] == expected_digest, (digest, artifact['digest'])
folder = package.parent / 'portable'
with zipfile.ZipFile(package) as archive:
    archive.extractall(folder)
executables = list(folder.rglob('Regularizaciones.exe'))
assert len(executables) == 1, executables
record = dict(run=run_id, rama=run['head_branch'], commit=revision, artefacto=artifact_id, sha256=digest, ejecutable=str(executables[0].relative_to(folder)))
with executables[0].open('rb') as exe_file:
    record['sha256_exe'] = hashlib.file_digest(exe_file,'sha256').hexdigest()
Path('evidencias').mkdir(exist_ok=True)
Path('evidencias/procedencia.json').write_text(json.dumps(record, indent=2), encoding='utf-8')
print('PORTABLE DE LA RAMA VERIFICADO', json.dumps(record), flush=True)
