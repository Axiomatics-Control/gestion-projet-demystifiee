"""Génère les modèles Excel de « La gestion de projet démystifiée »."""
import sys, os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
F = 'Arial'
EM, INK, GREY, EXC = '00A86B', '0B0F0D', '6B7570', '00875A'
fill = lambda c: PatternFill('solid', fgColor=c)
HEAD, INP, LIGHT, RED, ORA, GRN = fill(EM), fill('FFF8D6'), fill('E2F6ED'), fill('F8C9D6'), fill('FFE0A8'), fill('D7F2E5')
thin = Side(style='thin', color='C9D2CD'); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)

def sheet(wb, title, name, sub, heads, widths, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ws['A1'] = title; ws['A1'].font = Font(name=F, size=16, bold=True, color=INK)
    ws['A2'] = sub; ws['A2'].font = Font(name=F, size=10, italic=True, color=GREY)
    ws['A3'] = 'Cellules à remplir : fond jaune clair. Lignes en vert italique : exemple du projet L3, à remplacer. Les autres cellules sont calculées.'
    ws['A3'].font = Font(name=F, size=9, italic=True, color=GREY)
    for i, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(row=5, column=i, value=h)
        c.font = Font(name=F, size=10, bold=True, color='FFFFFF'); c.fill = HEAD; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[5].height = 32
    ws.freeze_panes = 'A6'
    return ws

def put(ws, r, c, v, fmt=None, inp=False, ex=False, bold=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name=F, size=10, italic=ex, bold=bold, color=EXC if ex else INK)
    cell.border = BOX; cell.alignment = Alignment(wrap_text=True, vertical='top')
    if inp: cell.fill = INP
    if fmt: cell.number_format = fmt
    return cell

def rows(ws, start, data, spec, ex_rows=0, extra=0):
    """spec: per column (kind, fmt). kind: 'in' (input) / 'f' (formula template with {r}) / 'txt' (fixed text)."""
    n = 0
    for k, row in enumerate(data + [[None] * len(spec)] * extra):
        r = start + k; n += 1
        for c, (kind, fmt) in enumerate(spec, 1):
            v = row[c - 1] if c - 1 < len(row) else None
            if kind == 'f':
                put(ws, r, c, v.format(r=r) if isinstance(v, str) else None, fmt)
            else:
                put(ws, r, c, v, fmt, inp=(kind == 'in'), ex=(k < ex_rows and v is not None))
    return start + n

def total(ws, r, label, cols_sum, first, last, fmt='#,##0'):
    put(ws, r, 1, label, bold=True)
    for c in cols_sum:
        put(ws, r, c, f'=SUM({L(c)}{first}:{L(c)}{last})', fmt, bold=True)

def valid(ws, rng, options):
    dv = DataValidation(type='list', formula1='"' + ','.join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)

def save(wb, name):
    wb.save(os.path.join(OUT, name)); print('ok', name)

K = '#,##0.0'; PCT = '0%'; D = 'DD/MM/YYYY'

# 1. WBS
wb = Workbook(); ws = sheet(wb, 'Liste des lots (WBS)', 'WBS', 'Tout ce que le projet doit produire. Ce qui n’est pas ici n’est ni planifié, ni budgété.',
    ['Code', 'Lot', 'Livrable', 'Critère de fin (vérifiable)', 'Responsable', 'Heures', 'Taux (€/h)', 'Coût (€)', 'Commentaire'], [8, 30, 26, 30, 16, 9, 9, 11, 22], True)
lots = [('1.1', 'Pilotage, réunions, reporting'), ('1.2', 'Consultation et choix de l’intégrateur'), ('1.3', 'Plan de prévention, consignations'), ('1.4', 'Heures des équipes usine'),
        ('2.1', 'Relevé de l’existant sur site'), ('2.2', 'Analyse fonctionnelle'), ('2.3', 'Schémas électriques'), ('2.4', 'Programme automate + IHM'), ('2.5', 'Sauvegarde et analyse du programme existant'),
        ('3.1', 'Matériel automatisme'), ('3.2', 'Variateurs'), ('3.3', 'Armoires et appareillage'), ('3.4', 'Pièces de rechange'),
        ('4.1', 'Câblage des armoires'), ('4.2', 'FAT : essais en atelier'), ('5.1', 'Dépose, pose, raccordement'), ('5.2', 'Essais point à point'), ('5.3', 'Mise en service + SAT'),
        ('5.4', 'Plan de retour arrière'), ('5.5', 'Marche avec produit, montée en cadence'), ('6.1', 'Dossier final, PV de réception'), ('6.2', 'Formation opérateurs et maintenance')]
data = []
for code, n in lots:
    if code == '2.3': data.append([code, n, 'Dossier de schémas, indice A', 'Visa de l’usine sans réserve bloquante', 'Projeteur intégrateur', 202.5, 85, '=F{r}*G{r}', ''])
    else: data.append([code, n, None, None, None, None, None, '=IF(F{r}="","",F{r}*G{r})', None])
spec = [('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', '#,##0.0'), ('in', '#,##0'), ('f', '#,##0'), ('in', None)]
end = rows(ws, 6, data, spec, extra=6)
for r in range(6, end):
    for c in (1, 2): ws.cell(row=r, column=c).font = Font(name=F, size=10, color=INK)
for c in (3, 4, 5, 6, 7): ws.cell(row=12, column=c).font = Font(name=F, size=10, italic=True, color=EXC)
for r in range(end - 6, end): ws.cell(row=r, column=8).value = f'=IF(F{r}="","",F{r}*G{r})'
total(ws, end, 'Total', [6, 8], 6, end - 1)
save(wb, 'wbs-lots.xlsx')

# 2. RACI
wb = Workbook(); roles = ['Chef de projet', 'Intégrateur', 'Production', 'Maintenance', 'Qualité', 'Direction usine', '(autre)']
ws = sheet(wb, 'Matrice RACI', 'RACI', 'R réalise · A tranche (un seul par ligne) · C consulté avant · I informé après.',
    ['Livrable ou décision'] + roles + ['Nombre de A', 'Contrôle'], [34] + [13] * 7 + [11, 22], True)
dec = [('Analyse fonctionnelle', 'A', 'R', 'C', 'C', 'C', 'I'), ('Schémas électriques', 'A', 'R', '', 'C', '', ''), ('Programme + IHM', 'A', 'R', 'C', 'C', '', ''),
       ('FAT', 'A', 'R', 'C', 'C', 'I', ''), ('Plan de prévention', 'R', 'C', 'I', 'C', '', 'A'), ('Go / no-go arrêt', 'R', 'C', 'C', 'C', 'C', 'A'), ('PV de réception', 'R', 'C', 'C', 'C', 'C', 'A')]
data = [list(d) + [''] + ['=COUNTIF(B{r}:H{r},"A")', '=IF(A{r}="","",IF(I{r}=1,"OK","Il faut un seul A"))'] for d in dec]
spec = [('in', None)] + [('in', None)] * 7 + [('f', '0'), ('f', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=0)
for k in range(6):
    r = end + k; put(ws, r, 1, None, inp=True)
    for c in range(2, 9): put(ws, r, c, None, inp=True)
    put(ws, r, 9, f'=COUNTIF(B{r}:H{r},"A")', '0'); put(ws, r, 10, f'=IF(A{r}="","",IF(I{r}=1,"OK","Il faut un seul A"))')
valid(ws, f'B6:H{end + 5}', ['R', 'A', 'C', 'I'])
ws.conditional_formatting.add(f'J6:J{end + 5}', FormulaRule(formula=[f'J6="Il faut un seul A"'], fill=RED))
save(wb, 'raci.xlsx')

# 3. Comparaison des offres
wb = Workbook(); ws = sheet(wb, 'Comparaison des offres', 'Offres', 'Comparer des heures et des hypothèses, pas des prix. Écart > 30 % ou zéro = une question écrite.',
    ['Lot', 'Ton estimation (h)', 'Offre A (h)', 'Écart A', 'Offre B (h)', 'Écart B', 'Offre C (h)', 'Écart C', 'Offres à questionner sur ce lot'], [30, 12, 11, 10, 11, 10, 11, 10, 34], True)
est = [('Relevé de l’existant', 40, 0), ('Sauvegarde, analyse programme', 35, 0), ('Analyse fonctionnelle', 70, 70), ('Schémas électriques', 203, 190), ('Programme automate', 280, 140), ('IHM', 120, 110),
       ('Câblage des armoires', 293, 300), ('FAT', 64, 0), ('Site : pose, essais, mise en service', 453, 440), ('Gestion de projet', 156, 95)]
ecart = lambda col: '=IF(OR(${c}{{r}}="",$B{{r}}="",$B{{r}}=0),"",${c}{{r}}/$B{{r}}-1)'.format(c=col)
data = [[n, e, a, ecart('C'), None, ecart('E'), None, ecart('G'), '=TRIM(IF(OR(AND(C{r}<>"",C{r}=0),IF(D{r}="",FALSE,ABS(D{r})>0.3)),"Offre A ","")&IF(OR(AND(E{r}<>"",E{r}=0),IF(F{r}="",FALSE,ABS(F{r})>0.3)),"Offre B ","")&IF(OR(AND(G{r}<>"",G{r}=0),IF(H{r}="",FALSE,ABS(H{r})>0.3)),"Offre C",""))'] for n, e, a in est]
spec = [('in', None), ('in', '#,##0'), ('in', '#,##0'), ('f', '+0%;-0%;0%'), ('in', '#,##0'), ('f', '+0%;-0%;0%'), ('in', '#,##0'), ('f', '+0%;-0%;0%'), ('f', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=4)
for r in range(end - 4, end):
    for c, col in ((4, 'C'), (6, 'E'), (8, 'G')): ws.cell(row=r, column=c).value = ecart(col).format(r=r)
    ws.cell(row=r, column=9).value = '=TRIM(IF(OR(AND(C{r}<>"",C{r}=0),IF(D{r}="",FALSE,ABS(D{r})>0.3)),"Offre A ","")&IF(OR(AND(E{r}<>"",E{r}=0),IF(F{r}="",FALSE,ABS(F{r})>0.3)),"Offre B ","")&IF(OR(AND(G{r}<>"",G{r}=0),IF(H{r}="",FALSE,ABS(H{r})>0.3)),"Offre C",""))'.format(r=r)
total(ws, end, 'Total des heures', [2, 3, 5, 7], 6, end - 1)
put(ws, end + 1, 1, 'Taux horaire moyen (€/h)', bold=True); [put(ws, end + 1, c, v, '#,##0', inp=True, ex=v is not None) for c, v in ((2, 85), (3, 80), (5, None), (7, None))]
put(ws, end + 2, 1, 'Montant main-d’œuvre (€)', bold=True)
for c in (2, 3, 5, 7): put(ws, end + 2, c, f'={L(c)}{end}*{L(c)}{end + 1}', '#,##0', bold=True)
for col in ('D', 'F', 'H'):
    ws.conditional_formatting.add(f'{col}6:{col}{end - 1}', FormulaRule(formula=[f'IF({col}6="",FALSE,ABS({col}6)>0.3)'], fill=RED))
save(wb, 'comparaison-offres.xlsx')

# 4. Registre des risques
wb = Workbook(); ws = sheet(wb, 'Registre des risques', 'Risques', 'Exposition = probabilité × impact. Une action vaut le coup si elle fait baisser l’exposition plus qu’elle ne coûte.',
    ['N°', 'Risque : cause → événement → conséquence', 'Propriétaire', 'Probabilité', 'Impact (k€)', 'Exposition (k€)', 'Action', 'Coût action (k€)', 'Probabilité après', 'Impact après (k€)', 'Exposition après (k€)', 'Gain (k€)', 'Décision', 'Statut'],
    [6, 40, 14, 11, 10, 11, 32, 11, 11, 11, 11, 10, 16, 12], True)
R = [('R1', 'Délai annoncé 14 sem. → variateurs livrés en retard → FAT repoussée', 0.30, 20, 'Commande anticipée, relance hebdo, location réservée', 2, 0.10, 12),
     ('R2', 'Plans pas à jour → découvertes à la dépose → travaux en plus', 0.50, 25, 'Relevé approfondi et sondages de câbles', 4, 0.30, 15),
     ('R3', 'Essais plus longs → arrêt prolongé de 2 jours → surcoûts', 0.25, 30, 'FAT complète avec simulation du process', 3, 0.10, 30),
     ('R9', 'Capteurs de 15 ans → panne pendant les essais → réparation', 0.30, 3, 'Remplacer tous les capteurs', 8, 0.05, 3)]
data = [[i, t, None, p, imp, '=IF(D{r}="","",D{r}*E{r})', a, c, p2, i2, '=IF(I{r}="","",I{r}*J{r})', '=IF(OR(F{r}="",K{r}=""),"",F{r}-K{r}-H{r})', '=IF(L{r}="","",IF(L{r}>0,"Lancer l’action","Accepter le risque"))', 'Ouvert'] for i, t, p, imp, a, c, p2, i2 in R]
spec = [('in', None), ('in', None), ('in', None), ('in', PCT), ('in', K), ('f', K), ('in', None), ('in', K), ('in', PCT), ('in', K), ('f', K), ('f', K), ('f', None), ('in', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=8)
for r in range(end - 8, end):
    for c, fml in ((6, '=IF(D{r}="","",D{r}*E{r})'), (11, '=IF(I{r}="","",I{r}*J{r})'), (12, '=IF(OR(F{r}="",K{r}=""),"",F{r}-K{r}-H{r})'), (13, '=IF(L{r}="","",IF(L{r}>0,"Lancer l’action","Accepter le risque"))')):
        ws.cell(row=r, column=c).value = fml.format(r=r)
total(ws, end, 'Total', [6, 8, 11], 6, end - 1, K)
put(ws, end + 1, 1, 'Coût total du risque avec les actions (k€)', bold=True); put(ws, end + 1, 6, f'=K{end}+SUMIF(M6:M{end - 1},"Lancer l’action",H6:H{end - 1})', K, bold=True)
valid(ws, f'N6:N{end - 1}', ['Ouvert', 'Action en cours', 'Réalisé', 'Clos'])
ws.conditional_formatting.add(f'F6:F{end - 1}', CellIsRule(operator='greaterThanOrEqual', formula=['8'], fill=RED))
save(wb, 'registre-risques.xlsx')

# 5. Suivi des commandes
wb = Workbook(); ws = sheet(wb, 'Suivi des commandes', 'Commandes', 'Pour chaque commande longue : date promise, date confirmée par écrit, et marge face au planning.',
    ['Fournisseur', 'Article', 'Lot WBS', 'Date de commande', 'Délai annoncé (sem.)', 'Date prévue', 'Date confirmée (écrite)', 'Écart (jours)', 'Nécessaire le', 'Marge (jours)', 'Statut'],
    [18, 24, 8, 13, 11, 13, 14, 10, 13, 10, 14], True)
d = lambda y, m, j: dt.date(y, m, j)
C = [('Fournisseur variateurs', '6 variateurs', '3.2', d(2027, 2, 26), 14, d(2027, 6, 11), d(2027, 6, 4)), ('Distributeur automatisme', 'CPU, cartes E/S, IHM', '3.1', d(2027, 4, 2), 10, None, d(2027, 6, 11)), ('Fabricant d’armoires', '2 armoires équipées', '3.3', d(2027, 3, 26), 8, None, d(2027, 6, 7))]
data = [[f, a, l, dc, s, '=IF(D{r}="","",D{r}+E{r}*7)', conf, '=IF(OR(G{r}="",F{r}=""),"",G{r}-F{r})', need, '=IF(I{r}="","",I{r}-IF(G{r}<>"",G{r},F{r}))', '=IF(J{r}="","",IF(J{r}<0,"EN RETARD",IF(J{r}<14,"À surveiller","OK")))'] for f, a, l, dc, s, conf, need in C]
spec = [('in', None), ('in', None), ('in', None), ('in', D), ('in', '0'), ('f', D), ('in', D), ('f', '0'), ('in', D), ('f', '0'), ('f', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=8)
for r in range(end - 8, end):
    for c, fml in ((6, '=IF(D{r}="","",D{r}+E{r}*7)'), (8, '=IF(OR(G{r}="",F{r}=""),"",G{r}-F{r})'), (10, '=IF(I{r}="","",I{r}-IF(G{r}<>"",G{r},F{r}))'), (11, '=IF(J{r}="","",IF(J{r}<0,"EN RETARD",IF(J{r}<14,"À surveiller","OK")))')):
        ws.cell(row=r, column=c).value = fml.format(r=r)
ws.conditional_formatting.add(f'K6:K{end - 1}', FormulaRule(formula=['K6="EN RETARD"'], fill=RED))
ws.conditional_formatting.add(f'K6:K{end - 1}', FormulaRule(formula=['K6="À surveiller"'], fill=ORA))
save(wb, 'suivi-commandes.xlsx')

# 6. Suivi CAPEX
wb = Workbook(); ws = sheet(wb, 'Suivi du CAPEX', 'CAPEX', 'Coût final prévu = engagé + reste à engager. Chaque commande et chaque facture porte un code de lot.',
    ['Code', 'Poste', 'Budget (k€)', 'Engagé (k€)', 'Facturé (k€)', 'Reste à engager (k€)', 'Coût final prévu (k€)', 'Écart (k€)'], [9, 32, 12, 12, 12, 14, 15, 11], True)
B = [('2·4·5', 'Main-d’œuvre intégrateur', 141, 141, 63.5, 0), ('—', 'Avenants intégrateur', 0, 11, 0, 6), ('3.1', 'Matériel automatisme', 38, 39.5, 39.5, 0), ('3.2', 'Variateurs', 26, 27, 27, 0), ('3.3', 'Armoires, appareillage', 48, 45, 30, 3),
     ('5.1', 'Pose : câbles, chemins, supports', 32, 8, 4, 29), ('3.4', 'Pièces de rechange', 8, 0, 0, 8), ('1.3', 'Sécurité, consignations', 4, 1, 1, 3), ('6.2', 'Formation', 6, 0, 0, 6), ('1.4', 'Heures internes usine', 18, 4, 4, 16), ('1.1', 'AMO, essais qualité', 10, 5, 3, 5)]
data = [list(b) + ['=D{r}+F{r}', '=G{r}-C{r}'] for b in B]
spec = [('in', None), ('in', None), ('in', K), ('in', K), ('in', K), ('in', K), ('f', K), ('f', '+#,##0.0;-#,##0.0;0.0')]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=4)
for r in range(end - 4, end): ws.cell(row=r, column=7).value = f'=IF(AND(D{r}="",F{r}=""),"",D{r}+F{r})'; ws.cell(row=r, column=8).value = f'=IF(G{r}="","",G{r}-C{r})'
total(ws, end, 'Total', [3, 4, 5, 6, 7, 8], 6, end - 1, K)
s = end + 2
labels = [('CAPEX accordé (k€)', 420, True), ('Aléas inclus dans le CAPEX (k€)', 27, True), ('Provision pour risques (k€)', 40, True),
          ('Aléas consommés', f'=IF(C{s + 1}=0,"",MAX(0,H{end})/C{s + 1})', False), ('Réserve non affectée (k€)', f'=C{s}-G{end}-C{s + 2}', False), ('Engagé / CAPEX', f'=D{end}/C{s}', False)]
for k, (lab, v, inp) in enumerate(labels):
    put(ws, s + k, 2, lab, bold=True); put(ws, s + k, 3, v, PCT if 'consommés' in lab or '/' in lab else K, inp=inp, ex=inp)
ws.conditional_formatting.add(f'C{s + 3}', CellIsRule(operator='greaterThan', formula=['0.75'], fill=RED))
save(wb, 'suivi-capex.xlsx')

# 7. Valeur acquise
wb = Workbook(); ws = sheet(wb, 'Valeur acquise', 'Valeur acquise', 'VP = ce qui devait être fait · VA = ce qui est fait, au prix prévu · CR = ce que ça a coûté.',
    ['Lot', 'Budget (k€)', 'Avancement prévu', 'Avancement réel (mesuré)', 'Coût réel (k€)', 'VP (k€)', 'VA (k€)', 'Règle de mesure'], [28, 11, 12, 14, 12, 10, 10, 34], True)
V = [('Relevé, sauvegarde', 6, 1, 1, 7.5, 'Tout ou rien'), ('Analyse fonctionnelle', 6, 1, 1, 7, '50 % au démarrage, 100 % à la signature'), ('Schémas électriques', 17, 1, 0.85, 18, 'Folios visés ÷ folios prévus'),
     ('Programme automate', 24, 0.8, 0.5, 15, 'Fonctions testées ÷ fonctions prévues'), ('IHM', 10, 0.8, 0.4, 5, 'Vues validées ÷ vues prévues'), ('Câblage armoires', 16, 0, 0, 0, 'E/S câblées et contrôlées ÷ 350'), ('FAT', 5, 0, 0, 0, 'Tout ou rien')]
data = [[n, b, p, a, c, '=B{r}*C{r}', '=B{r}*D{r}', m] for n, b, p, a, c, m in V]
spec = [('in', None), ('in', K), ('in', PCT), ('in', PCT), ('in', K), ('f', K), ('f', K), ('in', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=4)
for r in range(end - 4, end): ws.cell(row=r, column=6).value = f'=IF(B{r}="","",B{r}*C{r})'; ws.cell(row=r, column=7).value = f'=IF(B{r}="","",B{r}*D{r})'
total(ws, end, 'Total', [2, 5, 6, 7], 6, end - 1, K)
s = end + 2
ind = [('SPI (délai) = VA ÷ VP', f'=IF(F{end}=0,"",G{end}/F{end})', '0.00'), ('CPI (coût) = VA ÷ CR', f'=IF(E{end}=0,"",G{end}/E{end})', '0.00'),
       ('Coût final optimiste = CR + (budget − VA)', f'=E{end}+(B{end}-G{end})', K), ('Coût final tendance = budget ÷ CPI', f'=IF(OR(C{s + 1}="",C{s + 1}=0),"",B{end}/C{s + 1})', K),
       ('Coût final pessimiste = CR + (budget − VA) ÷ (CPI × SPI)', f'=IF(OR(C{s}="",C{s + 1}="",C{s}*C{s + 1}=0),"",E{end}+(B{end}-G{end})/(C{s}*C{s + 1}))', K)]
for k, (lab, f, fmt) in enumerate(ind):
    put(ws, s + k, 1, lab, bold=True); ws.merge_cells(start_row=s + k, start_column=1, end_row=s + k, end_column=2); put(ws, s + k, 3, f, fmt, bold=True)
for rr in (s, s + 1):
    ws.conditional_formatting.add(f'C{rr}', CellIsRule(operator='lessThan', formula=['0.85'], fill=RED))
    ws.conditional_formatting.add(f'C{rr}', CellIsRule(operator='between', formula=['0.85', '0.9499'], fill=ORA))
    ws.conditional_formatting.add(f'C{rr}', CellIsRule(operator='greaterThanOrEqual', formula=['0.95'], fill=GRN))
put(ws, s + 6, 1, 'Seuils : au-dessus de 0,95 dans les clous ; de 0,85 à 0,95 vigilance ; en dessous de 0,85 alerte.')
save(wb, 'valeur-acquise.xlsx')

# 8. Cahier de recette (FAT ou SAT)
wb = Workbook(); ws = sheet(wb, 'Cahier de recette (FAT ou SAT)', 'Recette', 'Les essais s’écrivent avant, avec le résultat attendu. Pendant les essais : OK ou non OK, rien d’autre.',
    ['N°', 'Sous-ensemble', 'Essai', 'Mode opératoire', 'Résultat attendu', 'Résultat obtenu', 'OK / Non OK', 'Bloquant ?', 'Visa', 'Date'], [6, 16, 26, 32, 28, 22, 11, 10, 10, 12], True)
T = [(1, 'Remplisseuse', 'Arrêt d’urgence', 'Appuyer sur l’AU du poste en marche', 'Arrêt immédiat de tous les moteurs du poste, défaut affiché', None, None, None),
     (2, 'Variateur V3', 'Marche avant à vitesse nominale', 'Démarrer en manuel depuis l’IHM', 'Le convoyeur tourne au bon sens, 1 450 tr/min affichés', None, None, None),
     (3, 'IHM', 'Changement de format', 'Choisir le format 250 ml sur la vue Recettes', 'Paramètres chargés en moins de 5 s, message de confirmation', None, None, None)]
data = [list(t) + [None, None] for t in T]
spec = [('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', D)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=40)
valid(ws, f'G6:G{end - 1}', ['OK', 'Non OK']); valid(ws, f'H6:H{end - 1}', ['Oui', 'Non'])
ws.conditional_formatting.add(f'G6:G{end - 1}', FormulaRule(formula=['G6="Non OK"'], fill=RED)); ws.conditional_formatting.add(f'G6:G{end - 1}', FormulaRule(formula=['G6="OK"'], fill=GRN))
s = end + 1
for k, (lab, f) in enumerate([('Essais prévus', f'=COUNTA(C6:C{end - 1})'), ('Essais OK', f'=COUNTIF(G6:G{end - 1},"OK")'), ('Essais non OK', f'=COUNTIF(G6:G{end - 1},"Non OK")'),
                              ('Dont bloquants', f'=COUNTIFS(G6:G{end - 1},"Non OK",H6:H{end - 1},"Oui")'), ('Avancement', f'=IF(C{s}=0,"",(C{s + 1}+C{s + 2})/C{s})')]):
    put(ws, s + k, 2, lab, bold=True); put(ws, s + k, 3, f, PCT if lab == 'Avancement' else '0', bold=True)
save(wb, 'cahier-recette.xlsx')

# 9. Planning d'arrêt au jour
wb = Workbook(); ws = sheet(wb, 'Planning de l’arrêt, au jour', 'Arrêt', 'Chaque jour, chaque tâche, chaque nom. Semaine 1 brancher, semaine 2 vérifier, semaine 3 produire.',
    ['Date', 'Heure', 'Activité', 'En clair', 'Qui', 'Fait ?', 'Commentaire'], [13, 8, 30, 46, 26, 9, 24], True)
A = [(d(2027, 8, 2), '7 h 30', 'Consignations, plan de prévention signé', 'Couper et verrouiller les énergies ; signer les règles de sécurité', 'Maintenance + intégrateur'),
     (d(2027, 8, 2), '10 h 00', 'Repérage des câbles', 'Étiqueter chaque câble de l’ancienne armoire', 'Intégrateur'),
     (d(2027, 8, 3), '7 h 30', 'Pose des nouvelles armoires', 'À côté des anciennes : retour arrière encore possible', 'Intégrateur, 2 équipes'),
     (d(2027, 8, 4), '7 h 30', 'Basculement des câbles : point de non-retour', 'Débrancher de l’ancienne, brancher sur la nouvelle', 'Intégrateur'),
     (d(2027, 8, 5), '7 h 30', 'Fin des raccordements, contrôle d’isolement', 'Aucun fil ne touche la terre avant la mise sous tension', 'Intégrateur'),
     (d(2027, 8, 9), '7 h 30', 'Essais point à point (350 E/S)', 'Chaque capteur et chaque sortie, un par un', '2 binômes + électricien usine'),
     (d(2027, 8, 12), '7 h 30', 'Mise en service à vide', 'La machine bouge morceau par morceau, sans produit', 'Automaticien intégrateur'),
     (d(2027, 8, 16), '7 h 30', 'Marche à vide complète', 'Toute la ligne ensemble ; réglage des cadences', 'Intégrateur + régleurs'),
     (d(2027, 8, 18), '7 h 30', 'Marche avec produit, SAT', 'De vrais flacons ; essais de réception sur site', 'Production, qualité, intégrateur'),
     (d(2027, 8, 20), '14 h 00', 'Décision de redémarrage', 'On produit lundi ? PV avec la liste des réserves', 'Chef de projet, production, intégrateur')]
data = [list(a) + [None, None] for a in A]
spec = [('in', D), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None), ('in', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=30)
valid(ws, f'F6:F{end - 1}', ['Oui', 'Non', 'En cours'])
ws.conditional_formatting.add(f'F6:F{end - 1}', FormulaRule(formula=['F6="Oui"'], fill=GRN)); ws.conditional_formatting.add(f'F6:F{end - 1}', FormulaRule(formula=['F6="Non"'], fill=RED))
put(ws, end + 1, 3, 'Activités faites', bold=True); put(ws, end + 1, 4, f'=COUNTIF(F6:F{end - 1},"Oui")&" sur "&COUNTA(C6:C{end - 1})', bold=True)
save(wb, 'planning-arret.xlsx')

# 10. Suivi des réserves
wb = Workbook(); ws = sheet(wb, 'Suivi des réserves', 'Réserves', 'Une réserve = un défaut qui n’empêche pas de produire en sécurité. Le dernier paiement attend la levée de toutes les réserves.',
    ['N°', 'Description', 'Type', 'Constatée le', 'Qui corrige', 'Pour quand', 'Levée le', 'Statut'], [6, 40, 12, 13, 18, 13, 13, 14], True)
Rv = [(1, 'Libellé IHM « Etiqueteuse » sans accent', 'Réserve', d(2027, 8, 20), 'Intégrateur', d(2027, 9, 15), None), (2, 'Dossier final (schémas tels que construits) non remis', 'Réserve', d(2027, 8, 20), 'Intégrateur', d(2027, 9, 20), None)]
data = [list(x) + ['=IF(B{r}="","",IF(G{r}<>"","Levée",IF(AND(F{r}<>"",TODAY()>F{r}),"En retard","Ouverte")))'] for x in Rv]
spec = [('in', None), ('in', None), ('in', None), ('in', D), ('in', None), ('in', D), ('in', D), ('f', None)]
end = rows(ws, 6, data, spec, ex_rows=len(data), extra=20)
for r in range(end - 20, end): ws.cell(row=r, column=8).value = f'=IF(B{r}="","",IF(G{r}<>"","Levée",IF(AND(F{r}<>"",TODAY()>F{r}),"En retard","Ouverte")))'
valid(ws, f'C6:C{end - 1}', ['Réserve', 'Bloquant'])
ws.conditional_formatting.add(f'H6:H{end - 1}', FormulaRule(formula=['H6="En retard"'], fill=RED)); ws.conditional_formatting.add(f'H6:H{end - 1}', FormulaRule(formula=['H6="Levée"'], fill=GRN))
put(ws, end + 1, 2, 'Réserves encore ouvertes', bold=True); put(ws, end + 1, 3, f'=COUNTIF(H6:H{end - 1},"Ouverte")+COUNTIF(H6:H{end - 1},"En retard")', '0', bold=True)
save(wb, 'suivi-reserves.xlsx')
