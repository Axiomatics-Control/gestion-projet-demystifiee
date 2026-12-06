// Génère les modèles Word de « La gestion de projet démystifiée »
const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
  BorderStyle, AlignmentType, LevelFormat, Footer, PageNumber, HeadingLevel } = require('docx');

const OUT = process.argv[2];
const W = 9638; // largeur utile A4 avec marges 2 cm (DXA)
const EM = '00A86B', INK = '0B0F0D', GREY = '6B7570', HEAD = 'E2F6ED';
const border = { style: BorderStyle.SINGLE, size: 4, color: 'C9D2CD' };
const borders = { top: border, bottom: border, left: border, right: border };

const run = (t, o = {}) => new TextRun({ text: t, font: 'Arial', size: o.size || 21, bold: o.b, italics: o.i, color: o.c });
const P = (t, o = {}) => new Paragraph({ spacing: { after: o.after ?? 100 }, children: Array.isArray(t) ? t : [run(t, o)] });
const G = t => P(t, { i: true, c: GREY, size: 19 });              // consigne « à remplir »
const EX = t => P('Exemple : ' + t, { i: true, c: EM, size: 19 }); // exemple projet L3
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t })] });
const BUL = t => new Paragraph({ numbering: { reference: 'bul', level: 0 }, spacing: { after: 60 }, children: [run(t)] });
const BOX = t => P([run('☐  ', { size: 22 }), run(t)], { after: 60 });
const cell = (t, w, o = {}) => new TableCell({ borders, width: { size: w, type: WidthType.DXA },
  shading: o.head ? { fill: HEAD, type: ShadingType.CLEAR } : undefined,
  margins: { top: 70, bottom: 70, left: 110, right: 110 },
  children: [new Paragraph({ children: [run(t || '', { b: o.head || o.b, i: o.ex, c: o.ex ? EM : undefined, size: 20 })] })] });
function TABLE(heads, rows, ratios, opt = {}) {
  const tot = ratios.reduce((a, b) => a + b, 0), ws = ratios.map(r => Math.floor(W * r / tot));
  ws[ws.length - 1] = W - ws.slice(0, -1).reduce((a, b) => a + b, 0);
  const trs = [];
  if (heads) trs.push(new TableRow({ tableHeader: true, children: heads.map((h, i) => cell(h, ws[i], { head: true })) }));
  rows.forEach(r => trs.push(new TableRow({ children: r.map((c, i) => cell(typeof c === 'object' && c ? c.t : c, ws[i], { ex: typeof c === 'object' && c && c.ex, b: opt.firstBold && i == 0 })) })));
  return [new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: ws, rows: trs }), P('', { after: 120 })];
}
const ex = t => ({ t, ex: true });
const blank = (n, c) => Array.from({ length: n }, () => Array(c).fill(''));

function doc(file, title, subtitle, body) {
  const d = new Document({
    styles: {
      default: { document: { run: { font: 'Arial', size: 21 } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { font: 'Arial', size: 26, bold: true, color: INK }, paragraph: { spacing: { before: 260, after: 120 }, keepNext: true, outlineLevel: 0 } }]
    },
    numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
    sections: [{
      properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [
        run(title + ' · page ', { size: 16, c: GREY }), new TextRun({ children: [PageNumber.CURRENT], font: 'Arial', size: 16, color: GREY }),
        run(' / ', { size: 16, c: GREY }), new TextRun({ children: [PageNumber.TOTAL_PAGES], font: 'Arial', size: 16, color: GREY })] })] }) },
      children: [
        new Paragraph({ spacing: { after: 40 }, children: [run(title, { size: 40, b: true, c: INK })] }),
        new Paragraph({ spacing: { after: 160 }, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: EM, space: 6 } }, children: [run(subtitle, { size: 20, c: GREY })] }),
        ...TABLE(null, [['Projet', ''], ['Référence', ''], ['Rédigé par', ''], ['Date · version', '']], [1, 3], { firstBold: true }),
        P([run('Mode d’emploi : ', { b: true, size: 18, c: GREY }), run('les textes en gris italique sont des consignes, les textes en vert sont des exemples tirés du projet de la ligne L3. Remplace-les par ton contenu, puis supprime-les.', { i: true, size: 18, c: GREY })], { after: 160 }),
        ...body]
    }]
  });
  return Packer.toBuffer(d).then(b => fs.writeFileSync(path.join(OUT, file), b));
}

const SIGN = (roles) => TABLE(['Rôle', 'Nom', 'Date', 'Visa'], roles.map(r => [r, '', '', '']), [3, 3, 2, 2]);
const JOBS = [];

JOBS.push(doc('fiche-projet.docx', 'Fiche projet', 'Une page pour dire ce qu’on livre, pour quand, avec quel budget, et qui décide.', [
  H1('1. Objectif'), G('En 2 ou 3 phrases : pourquoi ce projet, et quel résultat on attend.'),
  EX('Remplacer l’automate S7-300 de la ligne L3, dont les pièces deviennent introuvables, par un S7-1500 avec une nouvelle IHM, sans perte de cadence.'), P(''),
  H1('2. Périmètre'), G('Ce qui est dans le projet, et surtout ce qui n’y est pas : c’est ce qui évite les malentendus.'),
  ...TABLE(['Dans le projet', 'Hors projet'], [[ex('Automate, IHM, 6 variateurs, 2 armoires'), ex('Modification mécanique de la ligne')], [ex('Schémas, programme, essais, formation'), ex('Contrôle vision (à étudier plus tard)')], ['', ''], ['', '']], [1, 1]),
  H1('3. Dates clés'), G('Les jalons : à chaque date, ce qu’on vérifie.'),
  ...TABLE(['Jalon', 'Date', 'Ce qu’on vérifie'], [['Commande de l’intégrateur signée', '', ''], ['Matériels longs commandés', '', ''], ['Spécifications gelées', '', ''], ['FAT validée', '', ''], ['Go / no-go', '', ''], ['Redémarrage de la ligne', '', ''], ['Réception', '', '']], [3, 1.4, 3]),
  H1('4. Budget'), ...TABLE(['Poste', 'Montant (k€)', 'Commentaire'], [['CAPEX accordé', ex('420'), ''], ['Base estimée', ex('331'), ''], ['Aléas', ex('27'), ex('environ 8 % de la base')], ['Provision pour risques', ex('40'), ex('voir registre des risques')], ['Non affecté', ex('22'), '']], [2.5, 1.3, 3]),
  H1('5. Qui fait quoi'), ...TABLE(['Rôle', 'Nom'], [['Décide (directeur)', ''], ['Chef de projet', ''], ['Production', ''], ['Maintenance', ''], ['Qualité', ''], ['Sécurité', ''], ['Intégrateur', '']], [2, 3]),
  H1('6. Trois principaux risques'), ...TABLE(['Risque (cause → événement → conséquence)', 'Action'], [[ex('Délai des variateurs → livraison tardive → FAT repoussée'), ex('Commande dès le relevé')], ['', ''], ['', '']], [3, 2]),
  H1('7. Validation'), ...SIGN(['Directeur', 'Chef de projet'])]));

JOBS.push(doc('cahier-des-charges-consultation.docx', 'Cahier des charges de consultation', 'Ce que tu envoies aux intégrateurs pour obtenir des offres comparables.', [
  H1('1. Contexte et objet'), G('Qui est l’usine, quelle ligne, pourquoi ce projet. Une demi-page au plus.'),
  EX('Modernisation de l’automatisme de la ligne de conditionnement L3 (remplissage, bouchage, étiquetage, encaissage).'),
  H1('2. Description de l’existant'),
  ...TABLE(['Élément', 'Existant', 'Quantité'], [['Automate', ex('S7-300'), ex('1')], ['Entrées / sorties', '', ex('350')], ['Variateurs', '', ex('6')], ['Armoires', '', ex('2')], ['IHM', '', ''], ['Réseaux', '', '']], [2, 3, 1.2]),
  G('Joindre en annexe : schémas existants, sauvegarde du programme, photos, liste des E/S.'),
  H1('3. Besoin'), G('Ce que la ligne doit faire : fonctions, modes de marche, cadence, disponibilité. Renvoie à l’analyse fonctionnelle si elle existe.'),
  ...TABLE(['Exigence', 'Valeur attendue'], [[ex('Cadence nominale'), ''], [ex('Formats de produits'), ''], [ex('Temps de changement de format'), ''], ['', '']], [3, 2]),
  H1('4. Périmètre de la prestation'), G('Coche ce que l’intégrateur doit faire. Ce qui n’est pas coché est exclu.'),
  ...TABLE(['Lot', 'Inclus ?', 'Commentaire'], [['Relevé de l’existant', '☐ Oui ☐ Non', ''], ['Sauvegarde et analyse du programme existant', '☐ Oui ☐ Non', ''], ['Analyse fonctionnelle', '☐ Oui ☐ Non', ''], ['Schémas électriques', '☐ Oui ☐ Non', ''], ['Programme automate et IHM', '☐ Oui ☐ Non', ''], ['Fourniture du matériel', '☐ Oui ☐ Non', ''], ['Câblage des armoires', '☐ Oui ☐ Non', ''], ['FAT (essais en atelier)', '☐ Oui ☐ Non', ''], ['Pose, raccordement, essais sur site', '☐ Oui ☐ Non', ''], ['Mise en service et SAT', '☐ Oui ☐ Non', ''], ['Formation', '☐ Oui ☐ Non', ''], ['Dossier final (DOE)', '☐ Oui ☐ Non', ''], ['Astreinte après redémarrage', '☐ Oui ☐ Non', '']], [3.2, 1.4, 2]),
  H1('5. Livrables attendus'), BUL('Schémas électriques (format et logiciel à préciser), indice « tel que construit » en fin de projet'), BUL('Programme automate et IHM, sources commentées, sauvegarde finale'), BUL('Cahiers de recette FAT et SAT, PV signés'), BUL('Dossier final : notices, nomenclature, liste des E/S'), BUL('Supports de formation'),
  H1('6. Normes et standards'), G('Liste les normes et les standards de l’usine à respecter.'), EX('NF EN 60204-1 (équipement électrique des machines), standard de programmation de l’usine, charte IHM.'),
  H1('7. Planning imposé'), ...TABLE(['Étape', 'Date imposée'], [['Gel des spécifications', ''], ['FAT', ''], ['Début de l’arrêt de production', ''], ['Redémarrage', '']], [3, 2]),
  H1('8. Essais et réception'), G('FAT chez l’intégrateur, SAT sur site, sur cahier de recette validé à l’avance. Réception avec ou sans réserves.'),
  H1('9. Contenu attendu de l’offre'), BUL('Le détail en heures par lot, et les taux horaires'), BUL('Les hypothèses : nombre de folios, de vues IHM, de fonctions'), BUL('Le planning et l’équipe nominative (personnel clé)'), BUL('Les exclusions, clairement listées'), BUL('Des références de projets comparables'),
  H1('10. Conditions'), BUL('Paiement aux jalons : commande, études, FAT, mise en service, réception'), BUL('Pénalités de retard sur les jalons FAT et redémarrage'), BUL('Clause de personnel clé'), BUL('Garantie et astreinte après redémarrage'),
  H1('11. Calendrier de la consultation'), ...TABLE(['Étape', 'Date'], [['Envoi du dossier', ''], ['Visite obligatoire de la ligne', ''], ['Date limite des questions', ''], ['Remise des offres', ''], ['Choix de l’intégrateur', '']], [3, 2]),
  H1('12. Contact'), ...TABLE(null, [['Chef de projet', ''], ['Téléphone · e-mail', '']], [1, 3], { firstBold: true })]));

JOBS.push(doc('analyse-fonctionnelle.docx', 'Analyse fonctionnelle', 'Ce que la machine doit faire, fonction par fonction. Une fois signée, c’est le gel des spécifications.', [
  H1('1. Objet et documents de référence'), G('Le périmètre de ce document, et les documents qu’il complète (cahier des charges, analyse de risques machine, liste des E/S).'),
  H1('2. Description de la machine'), ...TABLE(['Sous-ensemble', 'Rôle', 'Actionneurs principaux'], [[ex('Remplisseuse'), ex('Remplir les flacons'), ex('Variateur pompe, vérins')], [ex('Boucheuse'), '', ''], [ex('Étiqueteuse'), '', ''], [ex('Encaisseuse'), '', ''], ['', '', '']], [2, 3, 3]),
  H1('3. Modes de marche'), ...TABLE(['Mode', 'Qui peut le choisir', 'Ce qui est autorisé'], [['Automatique', '', ''], ['Manuel', '', ''], ['Réglage', '', ''], ['Maintenance', '', '']], [2, 2, 4]),
  H1('4. Description des fonctions'), G('Une ligne par fonction. Copie le tableau autant de fois que nécessaire.'),
  ...TABLE(['Fonction', 'Démarrage', 'Déroulement', 'Arrêt', 'Défauts possibles'], [[ex('Remplissage'), ex('Flacon présent et bouché non'), ex('Dosage selon format'), ex('Volume atteint'), ex('Niveau cuve bas')], ['', '', '', '', ''], ['', '', '', '', '']], [1.6, 2, 2.4, 1.6, 2]),
  H1('5. Défauts et alarmes'), ...TABLE(['Code', 'Message affiché', 'Cause', 'Action opérateur', 'Arrêt ?'], [['', '', '', '', ''], ['', '', '', '', '']], [1, 2.5, 2, 2.5, 1]),
  H1('6. Sécurités'), G('Arrêts d’urgence, protecteurs, zones. Renvoie à l’analyse de risques de la machine : ce document ne la remplace pas.'),
  H1('7. IHM'), ...TABLE(['Vue', 'Contenu', 'Accès'], [[ex('Vue générale'), ex('État de chaque poste, cadence'), ex('Tous')], ['', '', '']], [2, 4, 1.5]),
  H1('8. Échanges avec les autres systèmes'), G('Supervision, MES, traçabilité : quelles données, dans quel sens, à quelle fréquence.'),
  H1('9. Validation (gel des spécifications)'), ...SIGN(['Responsable production', 'Chef de projet', 'Intégrateur'])]));

JOBS.push(doc('fiche-modification.docx', 'Fiche de modification', 'Après le gel des spécifications, toute demande passe par cette fiche. Pas de travaux sans décision écrite.', [
  ...TABLE(null, [['N° de fiche', ex('FM-007')], ['Date', ''], ['Demandeur', ex('Responsable production')], ['Objet', ex('Ajout d’un contrôle vision sur l’étiqueteuse')], ['Raison', ex('Réclamations clients sur des étiquettes décalées')], ['Description', '']], [1, 3], { firstBold: true }),
  H1('Impacts'), ...TABLE(['Sur', 'Impact', 'Détail'], [['Coût', ex('+18 k€'), ex('Devis intégrateur n° …')], ['Délai', ex('+1 semaine sur la FAT'), ex('La marge passe de 1 semaine à 0')], ['Risques', ex('Nouveau réglage à qualifier'), ''], ['Qualité · sécurité', '', '']], [1.4, 2, 3.5]),
  H1('Décision'), BOX('Acceptée'), BOX('Refusée'), BOX('Reportée (après l’arrêt, autre budget…)'), G('Motif de la décision :'), P(''),
  ...SIGN(['Décide (le « A » de la RACI)', 'Chef de projet'])]));

JOBS.push(doc('compte-rendu-reunion.docx', 'Compte rendu de réunion de suivi', '30 minutes, toujours les 5 mêmes points. Le plus important : la liste des actions.', [
  ...TABLE(null, [['Date · heure · lieu', ''], ['Présents', ''], ['Excusés', '']], [1, 3], { firstBold: true }),
  H1('1. Sécurité'), G('Incident, presque-accident, point d’attention.'), P(''),
  H1('2. Actions de la semaine dernière'), G('Relire la liste : fait ou pas fait ? Si non, pourquoi, et nouvelle date.'), P(''),
  H1('3. Planning : les 4 prochaines semaines'), G('Jalons à venir : prêts ou pas ?'), P(''),
  H1('4. Problèmes et décisions'), ...TABLE(['Problème', 'Décision', 'Décidé par'], [['', '', ''], ['', '', '']], [3, 3, 1.5]),
  H1('5. Liste des actions'), G('Une action = qui, quoi, pour quand. « On va regarder » n’est pas une action.'),
  ...TABLE(['N°', 'Action', 'Qui', 'Pour quand', 'État'], [[ex('12'), ex('Obtenir la date de livraison écrite des variateurs'), ex('Chef de projet'), ex('jeu. 10 juin'), ex('Fait')], ...blank(6, 5)], [0.6, 4, 1.6, 1.4, 1.1]),
  H1('Prochaine réunion'), G('Date, heure, lieu.')]));

JOBS.push(doc('rapport-comite.docx', 'Rapport de comité de pilotage', 'Une seule page. Si le lecteur ne lit que la première phrase et les décisions, il doit savoir quoi faire.', [
  H1('En une phrase'), EX('Prêts pour l’arrêt du 2 août, à condition de valider aujourd’hui un renfort sur l’IHM.'), P(''),
  H1('Météo'), G('Vert = dans le plan. Orange = un problème que je gère. Rouge = j’ai besoin d’une décision.'),
  ...TABLE(['Sujet', 'Couleur', 'En une ligne'], [['Délai', ex('Orange'), ex('Programme en retard, plan de rattrapage proposé')], ['Coût', ex('Orange'), ex('Aléas consommés à 98 %')], ['Qualité', ex('Vert'), '']], [1.3, 1.2, 4.5]),
  H1('Fait ce mois-ci · à venir'), ...TABLE(['Fait', 'À venir'], [[ex('Schémas validés'), ex('FAT le 16 juillet')], [ex('Variateurs et automate livrés'), ex('Go / no-go le 30 juillet')], ['', '']], [1, 1]),
  H1('Budget (k€)'), ...TABLE(['CAPEX', 'Engagé', 'Facturé', 'Coût final prévu', 'Provision risques', 'Aléas consommés'], [[ex('420'), ex('282'), ex('172'), ex('358'), ex('40'), ex('98 %')]], [1, 1, 1, 1.3, 1.3, 1.3]),
  H1('Décisions attendues'), ...TABLE(['N°', 'Décision demandée', 'Options et coût', 'Ma recommandation'], [[ex('1'), ex('Renfort IHM'), ex('6 k€ sur la réserve, ou FAT en retard'), ex('Valider le renfort')], ['2', '', '', '']], [0.5, 2.5, 2.5, 2]),
  H1('Risques principaux'), G('Trois au plus, avec l’action en cours.')]));

JOBS.push(doc('pv-fat.docx', 'Procès-verbal de FAT', 'Essais chez l’intégrateur, avant livraison. On ne signe que si les défauts bloquants sont corrigés.', [
  ...TABLE(null, [['Lieu', ''], ['Dates des essais', ''], ['Cahier de recette (référence · version)', '']], [1.5, 3], { firstBold: true }),
  H1('Participants'), ...TABLE(['Nom', 'Société · fonction', 'Signature'], blank(4, 3), [2, 3, 1.5]),
  H1('Résultat'), ...TABLE(['Essais prévus', 'Essais réalisés', 'OK', 'Non OK'], [['', '', '', '']], [1, 1, 1, 1]),
  H1('Défauts constatés'), ...TABLE(['N°', 'Description', 'Bloquant ?', 'Qui corrige', 'Pour quand'], blank(5, 5), [0.6, 4, 1.2, 1.6, 1.4]),
  H1('Conclusion'), BOX('FAT prononcée sans réserve'), BOX('FAT prononcée avec les réserves listées ci-dessus'), BOX('FAT non prononcée : nouveaux essais le …'),
  ...SIGN(['Client (usine)', 'Intégrateur'])]));

JOBS.push(doc('go-no-go.docx', 'Check-list go / no-go', 'Le dernier jour avant l’arrêt : on démonte l’ancien, ou on ne touche à rien.', [
  G('Pour chaque critère : la preuve, et OK ou non OK. Un seul critère bloquant non OK = no-go.'),
  ...TABLE(['Critère', 'Preuve', 'OK ?'], [['FAT validée, PV signé', '', '☐'], ['Défauts bloquants de la FAT corrigés', '', '☐'], ['Armoires livrées et contrôlées sur site', '', '☐'], ['Matériel complet (câbles, accessoires, pièces)', '', '☐'], ['Plan de prévention signé', '', '☐'], ['Consignations prévues (qui, quand)', '', '☐'], ['Équipes usine et intégrateur réservées', '', '☐'], ['Planning d’arrêt au jour validé', '', '☐'], ['Plan de retour arrière écrit', '', '☐'], ['Sauvegarde de l’ancien programme disponible', '', '☐'], ['Pièces de rechange sur place', '', '☐'], ['Production informée, stocks constitués', '', '☐']], [4, 3, 0.8]),
  H1('Décision'), BOX('GO : les travaux commencent le …'), BOX('NO-GO : on ne touche à rien. Prochaine fenêtre envisagée : …'), G('Motif :'), P(''),
  ...SIGN(['Directeur d’usine (décide)', 'Chef de projet', 'Intégrateur'])]));

JOBS.push(doc('plan-retour-arriere.docx', 'Plan de retour arrière', 'Ce qu’on fait si la ligne ne redémarre pas, et jusqu’à quand c’est encore possible.', [
  H1('1. Le point de non-retour'), G('Le moment à partir duquel l’ancienne installation ne peut plus être remise en route rapidement.'), EX('Mercredi 4 août, au basculement des câbles terrain sur les nouvelles armoires.'),
  H1('2. Ce qu’on garde en place jusque-là'), BUL('L’ancienne armoire, câblée et repérée'), BUL('La sauvegarde de l’ancien programme, testée'), BUL('Les plans de l’existant'),
  H1('3. Quand déclenche-t-on le retour arrière ?'), ...TABLE(['Situation', 'Décision'], [[ex('Nouvelles armoires non prêtes le mardi soir'), ex('Pas de basculement, report')], ['', '']], [3, 2]),
  H1('4. Qui décide'), G('Nom et fonction, et qui le remplace en son absence.'),
  H1('5. Étapes du retour arrière'), ...TABLE(['Étape', 'Qui', 'Durée'], [['Rebrancher les câbles sur l’ancienne armoire', '', ''], ['Recharger l’ancien programme', '', ''], ['Essais de redémarrage', '', ''], ['', '', '']], [4, 2, 1]),
  H1('6. Après le point de non-retour'), G('Le plan B : renfort de l’intégrateur, astreinte, production en mode dégradé, prolongation d’arrêt négociée.'),
  H1('7. Communication'), G('Qui prévient qui, et quand : direction, production, clients.')]));

JOBS.push(doc('pv-reception.docx', 'Procès-verbal de réception', 'L’usine accepte l’installation, avec ou sans réserves. Le dernier paiement suit la levée des réserves.', [
  ...TABLE(null, [['Installation réceptionnée', ''], ['Commande (référence)', ''], ['Analyse fonctionnelle (version)', ''], ['Cahier de recette SAT (version)', ''], ['Date de la réception', '']], [1.5, 3], { firstBold: true }),
  H1('Décision'), BOX('Réception prononcée sans réserve'), BOX('Réception prononcée avec les réserves ci-dessous'), BOX('Réception refusée : défaut bloquant (sécurité ou fonction promise)'),
  H1('Liste des réserves'), G('Une réserve = un défaut qui n’empêche pas de produire en sécurité. Chacune a un responsable et une date.'),
  ...TABLE(['N°', 'Description', 'Qui corrige', 'Pour quand', 'Levée le', 'Visa'], [[ex('1'), ex('Libellé IHM sans accent'), ex('Intégrateur'), ex('15 sept.'), '', ''], ...blank(5, 6)], [0.5, 3.5, 1.5, 1.2, 1.2, 0.9]),
  G('Date de départ de la garantie : selon les conditions de la commande.'),
  ...SIGN(['Usine (décide)', 'Chef de projet', 'Intégrateur'])]));

JOBS.push(doc('retour-experience.docx', 'Retour d’expérience', 'Une heure, 2 à 4 semaines après le redémarrage. On cherche ce qui s’est passé, pas qui a fauté.', [
  ...TABLE(null, [['Date', ''], ['Participants', '']], [1, 3], { firstBold: true }),
  H1('Les chiffres réels'), G('C’est ton historique : il rendra tes prochaines estimations plus justes.'),
  ...TABLE(['Indicateur', 'Prévu', 'Réel', 'Écart'], [['Budget (k€)', '', '', ''], ['Date de redémarrage', '', '', ''], ['Heures d’études', '', '', ''], ['Heures par E/S (programme)', '', '', ''], ['Heures par folio (schémas)', '', '', ''], ['Heures par vue IHM', '', '', ''], ['Délai des variateurs (semaines)', '', '', ''], ['Nombre de réserves à la réception', '', '', '']], [3, 1.3, 1.3, 1.3]),
  H1('Qu’est-ce qui a bien marché ?'), ...TABLE(null, blank(3, 1), [1]),
  H1('Qu’est-ce qui a coincé ?'), ...TABLE(null, blank(3, 1), [1]),
  H1('Que fait-on autrement la prochaine fois ?'), ...TABLE(['Action', 'Qui', 'Pour quand'], blank(4, 3), [4, 2, 1.5])]));

Promise.all(JOBS).then(() => console.log('docx ok:', JOBS.length));
