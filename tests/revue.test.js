'use strict';

// Tests de la revue des comptes (js/revue.js). Le moteur ne contient aucune
// règle : il applique un référentiel. Les règles « EX-… » et « F… » utilisées
// ici sont FICTIVES et ne servent qu'à vérifier le mécanisme ; le référentiel
// intégré (js/regles-revue.js) est vérifié à la fin. Les balances sont
// inventées. Le fichier .xlsx produit a aussi été vérifié dans Excel lui-même :
// ouverture sans réparation, filtres en place.
const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const C = require('../js/conversion.js');
const K = require('../js/classeur.js');
const R = require('../js/revue.js');

const exemple = (nom) => C.analyser(fs.readFileSync(path.join(__dirname, '..', 'exemples', nom))).lignes;
const classeur = (nom) => K.lire(new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'exemples', nom)))).lignes;

// Les nombres français sont écrits avec des espaces insécables.
const simple = (texte) => texte.replace(/[  ]/g, ' ');

const TITRES = ['Règle', 'Comptes', 'Sauf', 'Contrôle', 'Seuil', 'Libellé', 'Document', 'Référence'];
const regles = (...lignes) => R.lireReferentiel([TITRES, ...lignes]);

// Lecture d'un fichier ZIP (sans compression) : { nom: Buffer }.
function lireZip(morceaux) {
  const zip = Buffer.concat(morceaux.map((m) => Buffer.from(m)));
  const fin = zip.lastIndexOf(Buffer.from([0x50, 0x4B, 0x05, 0x06]));
  assert.ok(fin >= 0, 'fin de ZIP introuvable');
  const nombre = zip.readUInt16LE(fin + 10);
  let p = zip.readUInt32LE(fin + 16);
  const fichiers = {};
  for (let i = 0; i < nombre; i++) {
    assert.equal(zip.readUInt32LE(p), 0x02014B50);
    const crc = zip.readUInt32LE(p + 16);
    const taille = zip.readUInt32LE(p + 24);
    const longueurNom = zip.readUInt16LE(p + 28);
    const position = zip.readUInt32LE(p + 42);
    const nom = zip.toString('utf8', p + 46, p + 46 + longueurNom);
    const debut = position + 30 + zip.readUInt16LE(position + 26) + zip.readUInt16LE(position + 28);
    const contenu = zip.subarray(debut, debut + taille);
    assert.equal(zlib.crc32(contenu), crc, 'somme de contrôle de ' + nom);
    fichiers[nom] = contenu.toString('utf8');
    p += 46 + longueurNom + zip.readUInt16LE(p + 30) + zip.readUInt16LE(p + 32);
  }
  return fichiers;
}

describe('Revue : numéros de compte et montants', () => {
  it('reconnaît les numéros de compte, y compris auxiliaires', () => {
    assert.equal(R.numeroCompte('401000'), '401000');
    assert.equal(R.numeroCompte(' 401 000 '), '401000');
    assert.equal(R.numeroCompte('401000cee'), '401000CEE');
    for (const texte of ['', '40', 'Total', 'N° Compte', '1 250,00', '-401000', 'C401']) {
      assert.equal(R.numeroCompte(texte), null, texte);
    }
  });

  it('lit les montants, une case vide valant zéro', () => {
    assert.deepEqual(R.lireMontant(''), { valeur: 0, vide: true });
    assert.equal(R.lireMontant('1 250,50 €').valeur, 1250.5);
    assert.equal(R.lireMontant('-12,40').valeur, -12.4);
    assert.equal(R.lireMontant('(300,00)').valeur, -300);
    assert.equal(R.lireMontant('1 250,00 C').valeur, -1250);
    assert.equal(R.lireMontant('1 250,00 D').valeur, 1250);
    assert.equal(R.lireMontant('800,00 Cr').valeur, -800);
    assert.equal(R.lireMontant('n/a'), null);
    assert.equal(R.lireMontant('5 %'), null);
  });
});

describe('Revue : colonnes de la balance', () => {
  it('balance à six colonnes : les colonnes de soldes sont préférées aux mouvements', () => {
    const colonnes = R.detecterColonnes(exemple('balance-fictive.txt'));
    assert.equal(colonnes.compte, 0);
    assert.equal(colonnes.intitule, 1);
    assert.equal(colonnes.debit, 4);
    assert.equal(colonnes.credit, 5);
    assert.equal(colonnes.solde, -1);
    // Les deux premières colonnes de montants sont alors celles des mouvements.
    assert.deepEqual([colonnes.mvtDebit, colonnes.mvtCredit, colonnes.debutDebit, colonnes.debutCredit], [2, 3, -1, -1]);
    // La ligne de titre du document n'est pas prise pour un titre de colonne.
    assert.deepEqual(colonnes.entetes, ['N° Compte', 'Libellé', 'Débit', 'Crédit', 'Solde Débit', 'Solde Crédit']);
  });

  it('titres sur deux lignes : la dernière paire Débit / Crédit est celle des soldes', () => {
    const colonnes = R.detecterColonnes([
      ['', '', 'Mouvements', '', 'Soldes', ''],
      ['Compte', 'Intitulé', 'Débit', 'Crédit', 'Débit', 'Crédit'],
      ['401000', 'Fournisseurs', '100,00', '350,00', '', '250,00'],
      ['411000', 'Clients', '900,00', '400,00', '500,00', '']
    ]);
    assert.deepEqual([colonnes.compte, colonnes.intitule, colonnes.debit, colonnes.credit], [0, 1, 4, 5]);
    assert.deepEqual([colonnes.mvtDebit, colonnes.mvtCredit], [2, 3]);
  });

  it('balance à huit colonnes : soldes d’ouverture, mouvements, soldes de clôture', () => {
    // Classeur Excel : titres sur deux lignes, le titre du groupe n'étant écrit qu'au-dessus de la colonne « Débit ».
    const colonnes = R.detecterColonnes(classeur('balance-ohada-fictive.xlsx'));
    assert.deepEqual([colonnes.compte, colonnes.intitule], [1, 2]);
    assert.deepEqual([colonnes.debutDebit, colonnes.debutCredit, colonnes.mvtDebit, colonnes.mvtCredit, colonnes.debit, colonnes.credit],
      [3, 4, 5, 6, 7, 8]);
    assert.equal(colonnes.entetes[3], 'Solde début 01/01/2026 Débit');
    // Les titres décident, pas la place des colonnes.
    const desordre = R.detecterColonnes([
      ['Compte', 'Soldes fin de période Débit', 'Soldes fin de période Crédit', 'Mouvements Débit', 'Mouvements Crédit',
        'Soldes à nouveau Débit', 'Soldes à nouveau Crédit'],
      ['401000', '', '250,00', '100,00', '350,00', '', ''],
      ['411000', '500,00', '', '900,00', '400,00', '', '']
    ]);
    assert.deepEqual([desordre.debit, desordre.credit, desordre.mvtDebit, desordre.mvtCredit, desordre.debutDebit, desordre.debutCredit],
      [1, 2, 3, 4, 5, 6]);
  });

  it('sans titres parlants : six colonnes de montants sont ouverture, mouvements, clôture', () => {
    const colonnes = R.detecterColonnes([
      ['401000', 'Fournisseurs', '0', '100', '50', '200', '0', '250'],
      ['411000', 'Clients', '300', '0', '900', '700', '500', '0']
    ]);
    assert.deepEqual([colonnes.debutDebit, colonnes.debutCredit, colonnes.mvtDebit, colonnes.mvtCredit, colonnes.debit, colonnes.credit],
      [2, 3, 4, 5, 6, 7]);
  });

  it('solde dans une seule colonne', () => {
    const colonnes = R.detecterColonnes([
      ['Compte', 'Libellé', 'Débit', 'Crédit', 'Solde'],
      ['401000', 'Fournisseurs', '100,00', '350,00', '-250,00'],
      ['411000', 'Clients', '900,00', '400,00', '500,00']
    ]);
    assert.equal(colonnes.solde, 4);
    assert.deepEqual([colonnes.debit, colonnes.credit], [-1, -1]);
    assert.deepEqual([colonnes.mvtDebit, colonnes.mvtCredit], [2, 3]);
  });

  it('sans titres : les deux dernières colonnes de montants', () => {
    const colonnes = R.detecterColonnes([
      ['401000', 'Fournisseurs', '0,00', '250,00'],
      ['411000', 'Clients', '500,00', '0,00']
    ]);
    assert.deepEqual([colonnes.compte, colonnes.intitule, colonnes.debit, colonnes.credit], [0, 1, 2, 3]);
  });

  it('tableau sans numéro de compte : rien n’est deviné', () => {
    const colonnes = R.detecterColonnes([['Nom', 'Ville'], ['Dupont', 'Paris']]);
    assert.equal(colonnes.compte, -1);
    assert.equal(R.lireBalance([['Nom', 'Ville'], ['Dupont', 'Paris']], colonnes).complet, false);
  });
});

describe('Revue : lecture de la balance', () => {
  const lignes = exemple('balance-fictive.txt');
  const balance = R.lireBalance(lignes, R.detecterColonnes(lignes));
  const compte = (numero) => balance.comptes.find((c) => c.numero === numero);

  it('lit tous les comptes, sans les titres ni le total', () => {
    assert.equal(balance.complet, true);
    assert.equal(balance.comptes.length, 15);
    assert.equal(balance.ignorees, 3); // titre du document, titres des colonnes, total général
    assert.equal(balance.illisibles, 0);
  });

  it('solde positif s’il est débiteur, négatif s’il est créditeur', () => {
    assert.equal(compte('411000').solde, 12500);
    assert.equal(compte('401000').solde, -12450.5);
    assert.equal(compte('58000000').solde, 0);
    assert.equal(compte('401000CEE').intitule, 'FOURNISSEURS CEE');
    assert.equal(compte('401000').ligne, 6);
  });

  it('le solde tiré des mouvements est le même que celui des colonnes de soldes', () => {
    const parMouvements = R.lireBalance(lignes, { compte: 0, intitule: 1, debit: 2, credit: 3, solde: -1 });
    assert.deepEqual(parMouvements.comptes.map((c) => c.solde), balance.comptes.map((c) => c.solde));
  });

  it('lit aussi les soldes d’ouverture et les mouvements, et totalise chaque colonne', () => {
    const l = classeur('balance-ohada-fictive.xlsx');
    const b = R.lireBalance(l, R.detecterColonnes(l));
    assert.equal(b.comptes.length, 27);
    assert.equal(b.ignorees, 4); // titre, deux lignes de titres de colonnes, total général
    assert.deepEqual([b.ouverture, b.mouvements], [true, true]);
    const martin = b.comptes.find((c) => c.numero === '41110002');
    assert.deepEqual([martin.ligne, martin.ouverture, martin.mvtDebit, martin.mvtCredit, martin.solde], [17, 800000, 1180000, 300000, 1680000]);
    assert.equal(b.comptes.find((c) => c.numero === '40110001').ouverture, -1800000);
    assert.deepEqual(b.totaux, { debutDebit: 22900000, debutCredit: 22900000, mvtDebit: 63240000, mvtCredit: 63240000,
      finDebit: 35230000, finCredit: 35230000 });
    // Sans ces colonnes, la balance se lit comme avant.
    const sans = R.lireBalance(l, { compte: 1, intitule: 2, debit: 7, credit: 8 });
    assert.deepEqual([sans.ouverture, sans.mouvements], [false, false]);
    assert.deepEqual(sans.comptes.map((c) => c.solde), b.comptes.map((c) => c.solde));
    assert.equal(sans.comptes[0].ouverture, null);
  });

  it('une ligne de sous-total n’est pas un compte, un montant illisible n’est pas revu', () => {
    const b = R.lireBalance([
      ['401000', 'Fournisseurs', '0,00', '250,00'],
      ['401', 'Total fournisseurs', '0,00', '250,00'],
      ['411000', 'Clients', 'erreur', '0,00']
    ], { compte: 0, intitule: 1, debit: 2, credit: 3, solde: -1 });
    assert.deepEqual(b.comptes.map((c) => c.numero), ['401000', '411000']);
    assert.equal(b.ignorees, 1);
    assert.equal(b.illisibles, 1);
    assert.equal(b.comptes[1].solde, null);
    const r = R.appliquer(b, regles(['F1', '41', '', 'Solde débiteur', '', '', '', '']).regles);
    assert.equal(r.comptes[1].resultat, 'illisible');
    assert.equal(r.anomalies.length, 0);
  });
});

describe('Revue : référentiel de règles', () => {
  it('lit le fichier de règles d’exemple', () => {
    const ref = R.lireReferentiel(exemple('regles-fictives.txt'));
    assert.equal(ref.ok, true);
    assert.equal(ref.regles.length, 7);
    assert.deepEqual(ref.avertissements, []);
    assert.deepEqual(ref.documents, ['Exemple fictif']);
    assert.deepEqual(ref.regles.map((r) => r.controle),
      ['crediteur', 'debiteur', 'nul', 'debiteur', 'maximum', 'debiteur', 'crediteur']);
    assert.equal(ref.regles[4].seuil, 300);
    assert.deepEqual(ref.regles[2].comptes, [{ debut: '47' }, { debut: '58' }]);
    assert.deepEqual(ref.regles[5].comptes, [{ de: '60', a: '62' }]);
    assert.deepEqual(ref.regles[6].sauf, [{ debut: '409' }]);
  });

  it('reconnaît les colonnes à leur titre, dans n’importe quel ordre', () => {
    const ref = R.lireReferentiel([
      ['Document source', 'Type de contrôle', 'Compte', 'Page', 'N° règle', 'Anomalie'],
      ['Guide de revue', 'Créditeur', '401*', 'p. 12', 'A-1', 'Texte de la règle']
    ]);
    assert.equal(ref.ok, true);
    assert.deepEqual(ref.regles[0], {
      ref: 'A-1', ligne: 2, comptes: [{ debut: '401' }], texteComptes: '401*', sauf: [], texteSauf: '',
      controle: 'crediteur', seuil: null, libelle: 'Texte de la règle', note: '', document: 'Guide de revue', emplacement: 'p. 12'
    });
  });

  it('refuse un fichier sans les colonnes « Comptes » et « Contrôle »', () => {
    const ref = R.lireReferentiel([['Nom', 'Ville'], ['Dupont', 'Paris']]);
    assert.equal(ref.ok, false);
    assert.equal(ref.erreur, 'colonnes');
  });

  it('écarte et signale les lignes illisibles, sans rien deviner', () => {
    const ref = regles(
      ['F1', '401', '', 'Solde créditeur', '', '', 'Doc', ''],
      ['F2', 'fournisseurs', '', 'Solde créditeur', '', '', 'Doc', ''],
      ['F3', '', '', 'Solde créditeur', '', '', 'Doc', ''],
      ['F4', '411', '', 'À surveiller', '', '', 'Doc', ''],
      ['F5', '53', '', 'Maximum', '', '', 'Doc', ''],
      ['F6', '512', '', 'Débiteur ou créditeur', '', '', 'Doc', ''],
      ['F7', '47', 'divers', 'Solde nul', '', '', 'Doc', ''],
      ['F8', '65-60', '', 'Solde débiteur', '', '', 'Doc', ''],
      ['', '471', '', 'Soldé', '', '', '', '']
    );
    assert.deepEqual(ref.regles.map((r) => r.ref), ['F1', 'R2']);
    assert.deepEqual(ref.avertissements.map((a) => [a.ligne, a.motif]),
      [[3, 'comptes'], [4, 'comptes'], [5, 'controle'], [6, 'seuil'], [7, 'controle'], [8, 'sauf'], [9, 'comptes']]);
  });

  it('contrôles reconnus', () => {
    const cas = {
      'Solde débiteur': 'debiteur', 'DEBITEUR': 'debiteur', 'Débiteur ou nul': 'debiteur', 'solde créditeur': 'crediteur',
      'Solde nul': 'nul', 'Soldé': 'nul', 'Zéro': 'nul', 'Maximum': 'maximum', 'Solde maximum': 'maximum', 'Seuil': 'maximum'
    };
    for (const [texte, attendu] of Object.entries(cas)) assert.equal(R.lireControle(texte), attendu, texte);
    for (const texte of ['', 'Non nul', 'Non soldé', 'Débiteur ou créditeur', 'Variation']) {
      assert.equal(R.lireControle(texte), null, texte);
    }
  });

  it('contrôles sur les mouvements, sur l’ensemble de la balance, et contrôles laissés au réviseur', () => {
    const cas = {
      'Sans mouvement': 'sansMouvement', 'Compte non mouvementé': 'sansMouvement',
      'Ouverture débitrice non apurée': 'ouvertureDebit', 'Solde débiteur d\'ouverture non apuré': 'ouvertureDebit',
      'Ouverture créditrice non apurée': 'ouvertureCredit', 'Solde créditeur ancien': 'ouvertureCredit',
      'Équilibre': 'equilibre', 'Équilibre de la balance': 'equilibre',
      'Manuel': 'manuel', 'À réaliser par le réviseur': 'manuel'
    };
    for (const [texte, attendu] of Object.entries(cas)) assert.equal(R.lireControle(texte), attendu, texte);
    assert.equal(R.lireControle('Ouverture non apurée'), null); // débitrice ou créditrice ? rien n'est deviné
    // Chaque contrôle a son intitulé pour le fichier Excel.
    for (const code of Object.values(cas)) assert.ok(R.CONTROLES[code], code);
  });

  it('« Tous » vise tous les comptes ; un contrôle manuel ou d’équilibre peut ne viser aucun compte', () => {
    assert.deepEqual(R.lireComptes('Tous'), [{ debut: '' }]);
    const ref = regles(
      ['M1', '', '', 'Manuel', '', 'Vérifier les rapprochements', 'Doc', '§ 2'],
      ['E1', '', '', 'Équilibre', '', '', 'Doc', '§ 1'],
      ['S1', 'Tous', '', 'Sans mouvement', '', '', 'Doc', '§ 1'],
      ['S2', '', '', 'Sans mouvement', '', '', 'Doc', '§ 1']
    );
    assert.deepEqual(ref.regles.map((r) => [r.ref, r.controle, r.comptes.length]), [['M1', 'manuel', 0], ['E1', 'equilibre', 1], ['S1', 'sansMouvement', 1]]);
    assert.deepEqual(ref.avertissements.map((a) => [a.ligne, a.motif]), [[5, 'comptes']]);
  });

  it('la colonne « Précision » est reprise avec la règle', () => {
    const ref = R.lireReferentiel([['Règle', 'Comptes', 'Contrôle', 'Précision'], ['A', '52', 'Solde débiteur', 'Banques']]);
    assert.equal(ref.regles[0].note, 'Banques');
  });

  it('listes de comptes', () => {
    assert.deepEqual(R.lireComptes('401, 404 et 408'), [{ debut: '401' }, { debut: '404' }, { debut: '408' }]);
    assert.deepEqual(R.lireComptes('60 à 65 / 68'), [{ de: '60', a: '65' }, { debut: '68' }]);
    assert.deepEqual(R.lireComptes('40*'), [{ debut: '40' }]);
    assert.deepEqual(R.lireComptes(''), []);
    assert.equal(R.lireComptes('classe 4'), null);
    assert.equal(R.lireComptes('60-655'), null);
  });
});

describe('Revue : application des règles', () => {
  const lignes = exemple('balance-fictive.txt');
  const balance = R.lireBalance(lignes, R.detecterColonnes(lignes));
  const ref = R.lireReferentiel(exemple('regles-fictives.txt'));
  const resultat = R.appliquer(balance, ref.regles);
  const compte = (numero) => resultat.comptes.find((c) => c.numero === numero);

  it('signale les anomalies, avec la règle concernée', () => {
    assert.deepEqual(resultat.anomalies.map((a) => [a.compte.numero, a.regle.ref]), [
      ['401000CEE', 'EX-01'], ['401000CEE', 'EX-07'], ['41100DUP', 'EX-02'],
      ['47100000', 'EX-03'], ['51200000', 'EX-04'], ['53000000', 'EX-05']
    ]);
    assert.equal(simple(resultat.anomalies[0].constat), 'Solde débiteur de 2 500,00 : la règle attend un solde créditeur.');
    assert.equal(simple(resultat.anomalies[3].constat), 'Solde débiteur de 1 250,00 : la règle attend un solde nul.');
    assert.equal(simple(resultat.anomalies[5].constat), 'Solde débiteur de 420,00 : supérieur au seuil de 300,00.');
  });

  it('compte les comptes revus, sans anomalie, et hors règles', () => {
    assert.deepEqual(resultat.compteurs, { comptes: 15, avecAnomalie: 5, anomalies: 6, globales: 0, sansAnomalie: 4, horsRegles: 6,
      illisibles: 0, appliquees: 7, inapplicables: 0, manuelles: 0 });
    assert.equal(compte('401000').resultat, 'sans-anomalie');
    assert.deepEqual(compte('401000').regles, ['EX-01', 'EX-07']);
    assert.equal(compte('58000000').resultat, 'sans-anomalie');
    assert.equal(compte('10100000').resultat, 'hors-regles');
    assert.deepEqual(resultat.parRegle[6], { comptes: 2, anomalies: 1, etat: 'appliquee' });
  });

  it('la colonne « Sauf » retire des comptes de la règle', () => {
    // 40910000 commence par 40, mais aussi par 409 : la règle EX-07 ne le contrôle pas.
    assert.deepEqual(compte('40910000').regles, []);
    assert.equal(compte('40910000').resultat, 'hors-regles');
  });

  it('sans règle, rien n’est contrôlé : l’outil n’ajoute aucun contrôle', () => {
    const vide = R.appliquer(balance, []);
    assert.equal(vide.anomalies.length, 0);
    assert.equal(vide.compteurs.horsRegles, 15);
  });

  it('un écart d’arrondi n’est pas une anomalie', () => {
    const b = { comptes: [{ ligne: 1, numero: '471000', intitule: '', solde: 0.004, illisible: false }] };
    const r = R.appliquer(b, regles(['F1', '47', '', 'Solde nul', '', '', '', '']).regles);
    assert.equal(r.anomalies.length, 0);
    const seuil = regles(['F1', '53', '', 'Maximum', '300', '', '', '']).regles;
    const caisse = (solde) => R.appliquer({ comptes: [{ ligne: 1, numero: '530000', intitule: '', solde, illisible: false }] }, seuil);
    assert.equal(caisse(300).anomalies.length, 0);
    assert.equal(caisse(-300.01).anomalies.length, 1); // le seuil vaut dans les deux sens
  });
});

describe('Revue : mouvements, soldes d’ouverture, équilibre et contrôles manuels', () => {
  // Balance inventée : [compte, intitulé, ouverture D, ouverture C, mouvements D, mouvements C, clôture D, clôture C].
  const TITRES_BALANCE = ['Compte', 'Libellé', 'Ouverture Débit', 'Ouverture Crédit', 'Mouvements Débit', 'Mouvements Crédit', 'Solde Débit', 'Solde Crédit'];
  const lire = (...comptes) => {
    const l = [TITRES_BALANCE, ...comptes];
    return R.lireBalance(l, R.detecterColonnes(l));
  };
  const constats = (r) => r.anomalies.map((a) => simple(a.constat));

  it('compte sans mouvement', () => {
    const b = lire(['411001', 'A', '500', '', '', '', '500', ''], ['411002', 'B', '500', '', '100', '', '600', ''], ['411003', 'C', '', '', '', '', '', '']);
    const r = R.appliquer(b, regles(['S', 'Tous', '', 'Sans mouvement', '', '', '', '']).regles);
    assert.deepEqual(r.anomalies.map((a) => a.compte.numero), ['411001', '411003']);
    assert.deepEqual(constats(r), ['Aucun mouvement sur la période (solde débiteur de 500,00).', 'Aucun mouvement sur la période (solde nul).']);
  });

  it('solde d’ouverture non apuré : seule la part que les règlements de la période n’ont pas couverte est signalée', () => {
    const ref = regles(['C', '41', '', 'Ouverture débitrice non apurée', '', '', '', ''], ['F', '40', '', 'Ouverture créditrice non apurée', '', '', '', '']).regles;
    const b = lire(
      ['411001', 'Réglé en partie', '50000', '', '', '48500', '1500', ''],
      ['411002', 'Jamais réglé', '12000', '', '', '', '12000', ''],
      ['411003', 'Ouverture réglée, nouvelles factures', '475000', '', '2330600', '2332250', '473350', ''],
      ['411004', 'Nouveau client', '', '', '900', '', '900', ''],
      ['401001', 'Dette ancienne', '', '700', '', '', '', '700'],
      ['401002', 'Dette réglée', '', '700', '900', '1000', '', '800']
    );
    const r = R.appliquer(b, ref);
    assert.deepEqual(r.anomalies.map((a) => [a.compte.numero, a.regle.ref]), [['411001', 'C'], ['411002', 'C'], ['401001', 'F']]);
    assert.deepEqual(constats(r), [
      'Solde débiteur de 50 000,00 à l\'ouverture et 48 500,00 de crédits sur la période : il reste au moins 1 500,00 de ce solde d\'ouverture non apuré.',
      'Solde débiteur de 12 000,00 à l\'ouverture et aucun crédit sur la période : il reste au moins 12 000,00 de ce solde d\'ouverture non apuré.',
      'Solde créditeur de 700,00 à l\'ouverture et aucun débit sur la période : il reste au moins 700,00 de ce solde d\'ouverture non apuré.'
    ]);
  });

  it('équilibre de la balance : chaque écart entre débits et crédits est signalé, sur l’ensemble de la balance', () => {
    const ref = regles(['E', 'Tous', '', 'Équilibre', '', 'Vérifier l\'équilibre', 'Doc', '§ 1']).regles;
    const equilibree = lire(['101000', 'Capital', '', '1000', '', '', '', '1000'], ['521000', 'Banque', '1000', '', '200', '200', '1000', '']);
    assert.equal(R.appliquer(equilibree, ref).anomalies.length, 0);
    // Un résultat antérieur passé en mouvement plutôt qu'en solde d'ouverture.
    const b = lire(['101000', 'Capital', '', '1000', '', '', '', '1000'], ['130000', 'Résultat en instance', '', '', '300', '', '300', ''],
      ['521000', 'Banque', '700', '', '', '', '700', '']);
    const r = R.appliquer(b, ref);
    assert.deepEqual(constats(r), [
      'Mouvements de la période : total des débits 300,00, total des crédits 0,00, soit un écart de 300,00.',
      'Soldes d\'ouverture : total des débits 700,00, total des crédits 1 000,00, soit un écart de 300,00.'
    ]);
    assert.equal(r.anomalies[0].compte.numero, 'Balance');
    assert.equal(r.anomalies[0].compte.global, true);
    assert.deepEqual([r.compteurs.anomalies, r.compteurs.globales, r.compteurs.avecAnomalie], [2, 2, 0]);
    assert.deepEqual(r.parRegle[0], { comptes: 0, anomalies: 2, etat: 'appliquee' });
  });

  it('une balance auxiliaire (une seule classe de comptes) n’est pas équilibrée par nature : le contrôle n’est pas appliqué', () => {
    const b = lire(['411001', 'A', '500', '', '', '', '500', ''], ['411002', 'B', '', '', '100', '', '100', '']);
    const r = R.appliquer(b, regles(['E', 'Tous', '', 'Équilibre', '', '', '', '']).regles);
    assert.equal(r.anomalies.length, 0);
    assert.equal(r.parRegle[0].etat, 'partielle');
    assert.equal(r.compteurs.inapplicables, 1);
  });

  it('sans colonnes de mouvements ou d’ouverture, les règles qui en ont besoin ne sont pas appliquées (et le disent)', () => {
    const l = [['Compte', 'Libellé', 'Solde Débit', 'Solde Crédit'], ['411001', 'A', '500', ''], ['401001', 'B', '', '700']];
    const b = R.lireBalance(l, R.detecterColonnes(l));
    const ref = regles(['S', 'Tous', '', 'Sans mouvement', '', '', '', ''], ['C', '41', '', 'Ouverture débitrice non apurée', '', '', '', ''],
      ['D', '41', '', 'Solde débiteur', '', '', '', '']).regles;
    const r = R.appliquer(b, ref);
    assert.deepEqual(r.parRegle.map((p) => p.etat), ['sans-mouvements', 'sans-ouverture', 'appliquee']);
    assert.equal(r.anomalies.length, 0);
    assert.deepEqual(r.comptes[0].regles, ['D']);
    assert.equal(r.comptes[1].resultat, 'hors-regles');
    for (const etat of r.parRegle.map((p) => p.etat)) assert.ok(R.ETATS[etat], etat);
  });

  it('un contrôle manuel n’est jamais appliqué : il est listé à part dans le fichier Excel', () => {
    const ref = regles(['M1', '', '', 'Manuel', '', 'Vérifier les rapprochements bancaires', 'Guide', '§ 2'],
      ['D', '52', '', 'Solde débiteur', '', 'Banque créditrice', 'Guide', '§ 2']).regles;
    const b = lire(['521000', 'Banque', '', '', '', '100', '', '100']);
    const r = R.appliquer(b, ref);
    assert.deepEqual(r.parRegle.map((p) => p.etat), ['manuel', 'appliquee']);
    assert.deepEqual(r.comptes[0].regles, ['D']);
    assert.deepEqual([r.compteurs.appliquees, r.compteurs.manuelles], [1, 1]);
    const f = lireZip(R.genererXlsx(r, ref, { totaux: b.totaux, ouverture: b.ouverture, mouvements: b.mouvements }));
    assert.match(f['xl/workbook.xml'], /<sheet name="Contrôles manuels" sheetId="5" r:id="rId5"\/>/);
    assert.ok(f['xl/worksheets/sheet5.xml'].includes('Vérifier les rapprochements bancaires'));
    assert.ok(f['xl/worksheets/sheet5.xml'].includes('Conclusion du réviseur (à compléter)'));
    assert.ok(!f['xl/worksheets/sheet4.xml'].includes('Vérifier les rapprochements bancaires'), 'un contrôle manuel n’est pas dans la feuille des règles appliquées');
    // Synthèse : totaux de contrôle de la balance et décompte par partie du document.
    const s = f['xl/worksheets/sheet1.xml'];
    assert.match(s, /Soldes de clôture<\/t><\/is><\/c><c r="B\d+" s="2"><v>0<\/v><\/c><c r="C\d+" s="2"><v>100<\/v><\/c><c r="D\d+" s="2"><v>-100<\/v>/);
    assert.match(s, /Guide — § 2<\/t><\/is><\/c><c r="B\d+"><v>1<\/v><\/c><c r="C\d+"><v>1<\/v><\/c><c r="D\d+"><v>1<\/v>/);
  });
});

describe('Revue : fichier Excel (.xlsx)', () => {
  const lignes = exemple('balance-fictive.txt');
  const balance = R.lireBalance(lignes, R.detecterColonnes(lignes));
  const ref = R.lireReferentiel(exemple('regles-fictives.txt'));
  const resultat = R.appliquer(balance, ref.regles);
  const infos = { balance: 'balance <juin> & co.txt', date: '30/06/2026', referentiel: 'regles.txt', ignorees: balance.ignorees };
  const f = lireZip(R.genererXlsx(resultat, ref.regles, infos));

  it('ZIP valide, avec quatre feuilles', () => {
    for (const nom of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml',
      'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet4.xml']) {
      assert.ok(f[nom], nom + ' manquant');
      assert.ok(f[nom].startsWith('<?xml'), nom);
    }
    assert.match(f['xl/workbook.xml'], /<sheet name="Synthèse" sheetId="1" r:id="rId1"\/><sheet name="Anomalies" sheetId="2" r:id="rId2"\/>/);
    assert.match(f['xl/workbook.xml'], /<sheet name="Comptes revus" sheetId="3" r:id="rId3"\/><sheet name="Règles" sheetId="4" r:id="rId4"\/>/);
    assert.match(f['xl/_rels/workbook.xml.rels'], /Id="rId5"[^>]*Target="styles.xml"/);
  });

  it('synthèse : fichiers, compteurs, documents sources et rappel', () => {
    const s = f['xl/worksheets/sheet1.xml'];
    assert.ok(s.includes('balance &lt;juin&gt; &amp; co.txt'));
    assert.ok(s.includes('30/06/2026'));
    assert.match(s, /Comptes revus<\/t><\/is><\/c><c r="B7"><v>15<\/v>/);
    assert.match(s, /Anomalies signalées<\/t><\/is><\/c><c r="B9"><v>6<\/v>/);
    assert.match(s, /dont règles appliquées à cette balance<\/t><\/is><\/c><c r="B17"><v>7<\/v>/);
    assert.match(s, /Exemple fictif — -<\/t><\/is><\/c><c r="B22"><v>7<\/v><\/c><c r="C22"><v>6<\/v><\/c><c r="D22"><v>0<\/v>/);
    assert.match(s, /Exemple fictif<\/t><\/is><\/c><c r="B25"><v>7<\/v>/);
    assert.ok(!s.includes('Totaux lus dans la balance'), 'pas de totaux si la page ne les donne pas');
    assert.ok(s.includes('aucun contrôle, ratio ou élément n\'a été ajouté'));
    assert.ok(s.includes('il ne corrige rien'));
  });

  it('anomalies : compte, solde, constat, règle et document source, avec une colonne à compléter', () => {
    const a = f['xl/worksheets/sheet2.xml'];
    assert.match(a, /<dimension ref="A1:M7"\/>/);
    assert.match(a, /<autoFilter ref="A1:M7"\/>/);
    for (const titre of ['Niveau de risque (à compléter)', 'Correction recommandée (à compléter)', 'Analyse / justification (à compléter)']) {
      assert.ok(a.includes(titre), titre);
    }
    assert.match(a, /<c r="A2" t="inlineStr"><is><t xml:space="preserve">401000CEE<\/t>/);
    assert.match(a, /<c r="C2" s="2"><v>2500<\/v><\/c>/);
    assert.ok(!/<c r="D2"/.test(a), 'pas de solde créditeur pour un solde débiteur');
    assert.match(a, /<c r="D4" s="2"><v>800<\/v><\/c>/);
    assert.match(a, /<c r="F2" t="inlineStr"><is><t xml:space="preserve">EX-01<\/t>/);
    assert.match(a, /<c r="I2" t="inlineStr" s="3"><is><t xml:space="preserve">Exemple fictif<\/t>/);
    assert.ok(!/<c r="[KLM]2"/.test(a), 'colonnes à compléter laissées vides : l’outil ne propose ni risque ni correction');
  });

  it('comptes revus : tous les comptes, avec leur résultat', () => {
    const c = f['xl/worksheets/sheet3.xml'];
    assert.match(c, /<dimension ref="A1:L16"\/>/);
    assert.ok(c.includes('Aucune règle applicable'));
    assert.ok(c.includes('Aucune anomalie signalée'));
    assert.match(c, /<c r="I5" t="inlineStr"><is><t xml:space="preserve">EX-01, EX-07<\/t>/);
    assert.match(c, /<c r="L5"><v>6<\/v><\/c>/); // ligne du compte dans la balance
    // Mouvements du compte 401000 (colonnes « Débit » et « Crédit » de la balance).
    assert.match(c, /<c r="E5" s="2"><v>[\d.]+<\/v><\/c><c r="F5" s="2"><v>[\d.]+<\/v><\/c>/);
  });

  it('règles : le référentiel appliqué, avec le nombre de comptes concernés', () => {
    const r = f['xl/worksheets/sheet4.xml'];
    assert.match(r, /<dimension ref="A1:L8"\/>/);
    assert.match(r, /<c r="E6" s="2"><v>300<\/v><\/c>/);
    assert.match(r, /<c r="J8" t="inlineStr" s="3"><is><t xml:space="preserve">Appliquée<\/t><\/is><\/c><c r="K8"><v>2<\/v><\/c><c r="L8"><v>1<\/v><\/c>/);
    assert.match(f['xl/workbook.xml'], /<definedName name="_xlnm._FilterDatabase" localSheetId="3" hidden="1">'Règles'!\$A\$1:\$L\$8<\/definedName>/);
  });

  it('un texte qui ressemble à une formule reste un texte', () => {
    const b = { comptes: [{ ligne: 1, numero: '401000', intitule: '=1+1', solde: 5, illisible: false }] };
    const r = regles(['F1', '401', '', 'Solde créditeur', '', '@SOMME(A1)', '<Doc>', '']).regles;
    const g = lireZip(R.genererXlsx(R.appliquer(b, r), r, {}));
    assert.ok(g['xl/worksheets/sheet2.xml'].includes('<is><t xml:space="preserve">=1+1</t></is>'));
    assert.ok(g['xl/worksheets/sheet2.xml'].includes('&lt;Doc&gt;'));
    assert.ok(!/<f>/.test(g['xl/worksheets/sheet2.xml']));
  });

  it('refuse de créer une revue sans règle ou sans compte', () => {
    assert.throws(() => R.genererXlsx(resultat, [], infos));
    assert.throws(() => R.genererXlsx(R.appliquer({ comptes: [] }, ref.regles), ref.regles, infos));
  });
});

describe('Revue : référentiel intégré (js/regles-revue.js)', () => {
  const integre = require('../js/regles-revue.js');
  const ref = R.lireReferentiel(integre.lignes);
  const DOCUMENT = 'Prompt pour la revue des comptes - essai';

  it('toutes les lignes sont lisibles, et chaque règle cite son document, sa partie et le texte du document', () => {
    assert.equal(ref.ok, true);
    assert.deepEqual(ref.avertissements, []);
    assert.equal(ref.regles.length, integre.lignes.length - 1);
    assert.deepEqual(ref.documents, [DOCUMENT]);
    const vus = new Set();
    for (const regle of ref.regles) {
      assert.ok(!vus.has(regle.ref), 'règle en double : ' + regle.ref);
      vus.add(regle.ref);
      assert.equal(regle.document, DOCUMENT, regle.ref);
      assert.match(regle.emplacement, /^(\d+\. \S|Restitution attendue)/, regle.ref);
      assert.ok(regle.libelle.length > 10 && /\.$/.test(regle.libelle), 'texte du document manquant : ' + regle.ref);
      assert.ok(regle.note.length > 10, 'précision manquante : ' + regle.ref);
      // Le numéro de la règle est celui de la partie du document dont elle vient.
      if (/^\d/.test(regle.ref)) assert.equal(regle.ref.split('.')[0], regle.emplacement.split('.')[0], regle.ref);
    }
  });

  it('les dix familles de contrôles du document sont toutes reprises, appliquées ou laissées au réviseur', () => {
    const parties = [...new Set(ref.regles.map((r) => r.emplacement))];
    assert.equal(parties.length, 11);
    for (let n = 1; n <= 10; n++) assert.ok(parties.some((p) => p.startsWith(n + '. ')), 'partie ' + n);
    const manuelles = ref.regles.filter((r) => r.controle === 'manuel');
    assert.ok(manuelles.length >= 20 && manuelles.length < ref.regles.length);
    // Aucun seuil : le document n'en fixe pas, l'outil n'en invente pas.
    assert.ok(ref.regles.every((r) => r.controle !== 'maximum' && r.seuil === null));
    // Les écritures de correction ne sont pas proposées : l'outil signale, il ne corrige rien.
    assert.equal(ref.regles.find((r) => r.ref === 'R-C').controle, 'manuel');
  });

  it('balance fictive (classeur Excel) : les anomalies glissées dans l’exemple sont signalées, et elles seules', () => {
    const l = classeur('balance-ohada-fictive.xlsx');
    const b = R.lireBalance(l, R.detecterColonnes(l));
    const r = R.appliquer(b, ref.regles);
    const sansMouvement = r.anomalies.filter((a) => a.regle.ref === '1.5-a').map((a) => a.compte.numero);
    assert.deepEqual(sansMouvement, ['10130000', '11100000', '12100000', '13010000', '22200000', '24400000', '28440000', '31100000', '40110003', '43100000']);
    assert.deepEqual(r.anomalies.filter((a) => a.regle.ref !== '1.5-a').map((a) => [a.compte.numero, a.regle.ref]), [
      ['13010000', '9.3'],    // résultat antérieur non affecté
      ['40110002', '4.1'],    // fournisseur débiteur
      ['40110003', '4.2'],    // dette ancienne non apurée
      ['41110002', '3.2-a'],  // créance ancienne
      ['41110003', '3.3'],    // client créditeur
      ['44410000', '5.1-c'],  // TVA due débitrice
      ['52110000', '2.2-a'],  // banque créditrice
      ['57100000', '1.3-p'],  // caisse créditrice
      ['58500000', '2.3-a']   // virement interne non soldé
    ]);
    // La balance est équilibrée : aucune anomalie d'ensemble.
    assert.equal(r.compteurs.globales, 0);
    assert.equal(r.parRegle[ref.regles.findIndex((x) => x.ref === '1.1')].etat, 'appliquee');
    assert.equal(r.compteurs.inapplicables, 0);
    assert.equal(r.compteurs.manuelles, ref.regles.filter((x) => x.controle === 'manuel').length);
    // Le fichier Excel a ses cinq feuilles, et cite le document pour chaque anomalie.
    const f = lireZip(R.genererXlsx(r, ref.regles, { balance: 'balance-ohada-fictive.xlsx', totaux: b.totaux, ouverture: true, mouvements: true }));
    assert.ok(f['xl/worksheets/sheet5.xml']);
    assert.equal(f['xl/worksheets/sheet2.xml'].split(DOCUMENT).length - 1, r.anomalies.length);
    assert.match(f['xl/worksheets/sheet1.xml'], /Soldes d'ouverture<\/t><\/is><\/c><c r="B\d+" s="2"><v>22900000<\/v><\/c><c r="C\d+" s="2"><v>22900000<\/v><\/c><c r="D\d+" s="2"><v>0<\/v>/);
  });

  it('sans règle, rien n’est contrôlé : le moteur lui-même ne contient aucun contrôle', () => {
    const l = classeur('balance-ohada-fictive.xlsx');
    const vide = R.appliquer(R.lireBalance(l, R.detecterColonnes(l)), []);
    assert.equal(vide.anomalies.length, 0);
    assert.equal(vide.compteurs.horsRegles, 27);
  });
});
