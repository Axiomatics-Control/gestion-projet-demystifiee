"""Prépare une nouvelle version de l'application (à lancer avant le commit).

    python outils/publier.py 1.1.0 "Modules 4 et 5 : ressources et budget CAPEX." "Autre nouveauté."

Met à jour, de façon cohérente :
  - index.html  : numéro de version affiché + historique des versions
  - sw.js       : nom du cache (c'est ce changement qui déclenche la mise à jour sur les appareils)
  - version.json: version annoncée aux applications installées, avec les nouveautés
"""
import json, re, sys, datetime, pathlib

MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août',
        'septembre', 'octobre', 'novembre', 'décembre']
root = pathlib.Path(__file__).resolve().parent.parent

def main():
    if len(sys.argv) < 3 or not re.fullmatch(r'\d+\.\d+\.\d+', sys.argv[1]):
        sys.exit(__doc__)
    v, notes = sys.argv[1], [n.replace("'", '’') for n in sys.argv[2:]]
    t = datetime.date.today()
    d = f'{t.day} {MOIS[t.month - 1]} {t.year}'

    idx = root / 'index.html'
    s = idx.read_text(encoding='utf8')
    old = re.search(r"const APP=\{v:'([\d.]+)'", s).group(1)
    if [int(x) for x in v.split('.')] <= [int(x) for x in old.split('.')]:
        sys.exit(f'La version {v} doit être supérieure à la version actuelle {old}.')
    s = re.sub(r"const APP=\{v:'[\d.]+',d:'[^']*'\};", f"const APP={{v:'{v}',d:'{d}'}};", s)
    s = s.replace('id="chip">v' + old + '<', 'id="chip">v' + v + '<')
    entry = "{v:'%s',d:'%s',n:[%s]},\n" % (v, d, ','.join("'%s'" % n for n in notes))
    s = s.replace('const LOG=[\n', 'const LOG=[\n' + entry, 1)
    idx.write_text(s, encoding='utf8')

    sw = root / 'sw.js'
    sw.write_text(re.sub(r"const VERSION = 'gpd-[\d.]+';", f"const VERSION = 'gpd-{v}';",
                         sw.read_text(encoding='utf8')), encoding='utf8')

    (root / 'version.json').write_text(
        json.dumps({'version': v, 'date': d, 'notes': notes}, ensure_ascii=False, indent=2) + '\n',
        encoding='utf8')
    print(f'Version {old} → {v} prête. Commit + push : les applications installées proposeront la mise à jour.')

main()
