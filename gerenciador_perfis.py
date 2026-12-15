import json
from pathlib import Path

def save(path,profile):
    Path(path).write_text(json.dumps(profile,ensure_ascii=False,indent=2),encoding='utf-8')
def load(path):
    p=json.loads(Path(path).read_text(encoding='utf-8'))
    if p.get('version')!=1: raise ValueError('Versão de perfil incompatível')
    return p
