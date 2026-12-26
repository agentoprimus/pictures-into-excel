# Writes an export with KoboToolbox's own library (github.com/kobotoolbox/formpack) plus a ZIP in the server's layout. fpenv/bin/python kobo.py DIR
import sys, os, uuid, random, zipfile, formpack
D = sys.argv[1] + '/kobo'; os.makedirs(D, exist_ok=True); random.seed(3)
form = {'title': 'Water points', 'version': 'v1', 'content': {'survey': [
    {'type': 'text', 'name': 'village', 'label': ['Village']}, {'type': 'image', 'name': 'photo', 'label': ['Take a photo']},
    {'type': 'begin_repeat', 'name': 'damage', 'label': ['Damage']}, {'type': 'text', 'name': 'what', 'label': ['What is damaged?']}, {'type': 'image', 'name': 'dphoto', 'label': ['Photo of the damage']}, {'type': 'end_repeat'}]}}
subs, shots, n = [], [], 0
def shot(root, name):
    global n; n += 1; shots.append((root, name, n)); return name
for i in range(6):
    cur, root = str(uuid.UUID(int=random.getrandbits(128))), None
    root = str(uuid.UUID(int=random.getrandbits(128))) if i == 2 else cur   # record 2 was edited later: _uuid changed, rootUuid did not
    first = {0: 'image.jpg', 1: 'image.jpg', 2: 'image.jpg', 3: 'My photo (1).jpg', 4: '1735200000000.jpg'}.get(i)
    s = {'_id': 100 + i, '_uuid': cur, 'meta/rootUuid': 'uuid:' + root, '_submission_time': '2026-12-20T10:00:00', '_submitted_by': 'field_team', '_status': 'submitted_via_web', '__version__': 'v1', '_validation_status': '', 'village': f'V{i}', '_attachments': []}
    if first: s['photo'] = shot(root, first)
    s['damage'] = [{'damage/what': f'part {i}.{k}', 'damage/dphoto': shot(root, f'crack-{k}.jpg')} for k in range(i % 3)]
    s['_attachments'] = [{'filename': f'me/attachments/f/{root}/{b}', 'question_xpath': '', 'download_url': f'https://example.org/api/{b}'} for r, b, _ in shots if r == root]; subs.append(s)
pack = formpack.FormPack([form], 'Water points')
o = pack.export(versions=pack.versions.keys(), lang=None, group_sep='/', multiple_select='both', hierarchy_in_labels=False, force_index=True, xls_types_as_text=True, include_media_url=True,
                copy_fields=('_id', '_uuid', '_submission_time', '_validation_status', '_status', '_submitted_by', '__version__', 'meta/rootUuid'))
o.to_xlsx(D + '/export.xlsx', subs)
from PIL import Image
import io, re
with zipfile.ZipFile(D + '/media.zip', 'w') as z:
    for root, name, k in shots:
        b = io.BytesIO(); Image.new('RGB', (400, 300), (30 + 10 * k,) * 3).save(b, 'JPEG'); z.writestr(f'me/attachments/0123abcd/{root}/' + re.sub(r'(?u)[^-\w.]', '', name.replace(' ', '_')), b.getvalue())
open(D + '/want.txt', 'w').write('\n'.join(f'{r} {n} {k}' for r, n, k in shots)); print(len(subs), 'records,', len(shots), 'photos')
