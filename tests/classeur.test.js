'use strict';

// Tests de la lecture des classeurs Excel (js/classeur.js) : décompression
// comparée à celle de Node.js, archive ZIP, XML d'une feuille. Le classeur
// d'exemple (exemples/balance-ohada-fictive.xlsx) a été enregistré par Excel
// lui-même ; ses données sont inventées.
const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const K = require('../js/classeur.js');
const R = require('../js/revue.js');

const octets = (tampon) => new Uint8Array(tampon);
const exemple = (nom) => octets(fs.readFileSync(path.join(__dirname, '..', 'exemples', nom)));

// Suite de nombres toujours la même : des données « au hasard » reproductibles.
function hasard(taille, graine) {
  const b = Buffer.alloc(taille);
  let x = graine;
  for (let i = 0; i < taille; i++) {
    x = (x * 1103515245 + 12345) & 0x7FFFFFFF;
    b[i] = (x >> 16) & 0xFF;
  }
  return b;
}

// Fabrique une archive ZIP : { nom: contenu }, compressée ou non.
function zip(fichiers, { compresser = true, abimer = null } = {}) {
  const locaux = [];
  const centraux = [];
  let position = 0;
  for (const [nom, texte] of Object.entries(fichiers)) {
    const contenu = Buffer.isBuffer(texte) ? texte : Buffer.from(texte, 'utf8');
    let donnees = compresser ? zlib.deflateRawSync(contenu) : contenu;
    if (abimer === nom) {
      donnees = Buffer.from(donnees);
      donnees[donnees.length >> 1] ^= 0x55;
    }
    const n = Buffer.from(nom, 'utf8');
    const entete = Buffer.alloc(30);
    entete.writeUInt32LE(0x04034B50, 0);
    entete.writeUInt16LE(20, 4);
    entete.writeUInt16LE(compresser ? 8 : 0, 8);
    entete.writeUInt32LE(zlib.crc32(contenu), 14);
    entete.writeUInt32LE(donnees.length, 18);
    entete.writeUInt32LE(contenu.length, 22);
    entete.writeUInt16LE(n.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014B50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(compresser ? 8 : 0, 10);
    central.writeUInt32LE(zlib.crc32(contenu), 16);
    central.writeUInt32LE(donnees.length, 20);
    central.writeUInt32LE(contenu.length, 24);
    central.writeUInt16LE(n.length, 28);
    central.writeUInt32LE(position, 42);
    locaux.push(entete, n, donnees);
    centraux.push(central, n);
    position += 30 + n.length + donnees.length;
  }
  const repertoire = Buffer.concat(centraux);
  const fin = Buffer.alloc(22);
  fin.writeUInt32LE(0x06054B50, 0);
  fin.writeUInt16LE(Object.keys(fichiers).length, 8);
  fin.writeUInt16LE(Object.keys(fichiers).length, 10);
  fin.writeUInt32LE(repertoire.length, 12);
  fin.writeUInt32LE(position, 16);
  return octets(Buffer.concat([...locaux, repertoire, fin]));
}

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const classeur = (feuilles, chaines, options) => {
  const fichiers = {
    'xl/workbook.xml': '<?xml version="1.0"?><workbook ' + NS + '><sheets>' +
      feuilles.map((f, i) => '<sheet name="' + f.nom + '" sheetId="' + (i + 1) + '"' + (f.cachee ? ' state="hidden"' : '') + ' r:id="rId' + (i + 1) + '"/>').join('') +
      '</sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0"?><Relationships>' +
      feuilles.map((f, i) => '<Relationship Id="rId' + (i + 1) + '" Type="worksheet" Target="worksheets/f' + (i + 1) + '.xml"/>').join('') + '</Relationships>'
  };
  if (chaines) fichiers['xl/sharedStrings.xml'] = '<?xml version="1.0"?><sst ' + NS + '>' + chaines + '</sst>';
  feuilles.forEach((f, i) => {
    fichiers['xl/worksheets/f' + (i + 1) + '.xml'] = '<?xml version="1.0"?><worksheet ' + NS + '><sheetData>' + f.xml + '</sheetData></worksheet>';
  });
  return zip(fichiers, options);
};

describe('Classeur : décompression', () => {
  const source = fs.readFileSync(path.join(__dirname, '..', 'js', 'tcd.js'));
  const donnees = {
    'rien': Buffer.alloc(0),
    'un octet': Buffer.from('a'),
    'texte répétitif': Buffer.from('<row r="4"><c r="B4"><v>10130000</v></c></row>'.repeat(3000)),
    'code source': source,
    'octets identiques': Buffer.alloc(70000, 7),
    'données au hasard': hasard(200000, 12345),
    'mélange': Buffer.concat([source, hasard(5000, 7), source])
  };
  const reglages = {
    'non compressé': { level: 0 },
    'rapide': { level: 1 },
    'normal': { level: 6 },
    'maximum': { level: 9 },
    'codes fixes': { strategy: zlib.constants.Z_FIXED },
    'codes de Huffman seuls': { strategy: zlib.constants.Z_HUFFMAN_ONLY },
    'répétitions seules': { strategy: zlib.constants.Z_RLE },
    'petite fenêtre': { windowBits: 9, level: 9 }
  };

  for (const [nomReglage, reglage] of Object.entries(reglages)) {
    it('redonne exactement les données compressées par Node.js (' + nomReglage + ')', () => {
      for (const [nom, contenu] of Object.entries(donnees)) {
        const resultat = K.decompresser(octets(zlib.deflateRawSync(contenu, reglage)), contenu.length);
        assert.ok(resultat, nom);
        assert.equal(Buffer.compare(Buffer.from(resultat), contenu), 0, nom);
      }
    });
  }

  it('refuse des données abîmées, tronquées ou d’une autre taille que celle annoncée', () => {
    const contenu = donnees['code source'];
    const compresse = zlib.deflateRawSync(contenu);
    assert.equal(K.decompresser(octets(compresse.subarray(0, compresse.length - 20)), contenu.length), null);
    assert.equal(K.decompresser(octets(compresse), contenu.length - 1), null);
    assert.equal(K.decompresser(octets(compresse), contenu.length + 1), null);
    assert.equal(K.decompresser(octets(Buffer.from([0x07, 0xFF, 0xFF])), 10), null); // type de bloc inconnu
    assert.equal(K.decompresser(octets(Buffer.alloc(0)), 0), null);
  });

  it('somme de contrôle identique à celle de Node.js', () => {
    for (const contenu of Object.values(donnees)) assert.equal(K.crc32(octets(contenu)), zlib.crc32(contenu));
  });
});

describe('Classeur : classeur enregistré par Excel', () => {
  const lu = K.lire(exemple('balance-ohada-fictive.xlsx'));

  it('lit la feuille, case par case : la case B4 du classeur est lignes[3][1]', () => {
    assert.equal(lu.ok, true);
    assert.equal(lu.feuille, 'Balance');
    assert.equal(lu.nbFeuilles, 1);
    assert.equal(lu.lignes.length, 31);
    assert.equal(lu.colonnes, 9);
    assert.deepEqual(lu.lignes[1], ['', '', '', 'Solde début 01/01/2026', '', 'Mouvements', '', 'Solde fin 30/11/2026']);
    assert.deepEqual(lu.lignes[2], ['', 'Compte', 'Libellé', 'Débit', 'Crédit', 'Débit', 'Crédit', 'Débit', 'Crédit']);
    assert.deepEqual(lu.lignes[3], ['', '10130000', 'Capital souscrit, appelé, versé, non amorti', '0', '10000000', '0', '0', '0', '10000000']);
    assert.deepEqual(lu.lignes[30], ['', '', 'Total général', '22900000', '22900000', '63240000', '63240000', '35230000', '35230000']);
  });

  it('les nombres sont rendus comme Excel les affiche, avec la virgule française', () => {
    assert.deepEqual(['2461915', '0.30000000000000004', '1.5E-3', '-12.50', '4011000100', '1234.5600000000001', ''].map(K.texteNombre),
      ['2461915', '0,3', '0,0015', '-12,5', '4011000100', '1234,56', '']);
    // Ces textes sont relus tels quels par la revue.
    assert.equal(R.lireMontant(K.texteNombre('1234.5600000000001')).valeur, 1234.56);
    assert.equal(R.numeroCompte(K.texteNombre('4011000100')), '4011000100');
  });

  it('le classeur d’exemple ne contient aucune information personnelle (auteur, société)', () => {
    const texte = Buffer.from(exemple('balance-ohada-fictive.xlsx')).toString('latin1');
    assert.ok(!/<dc:creator>[^<]/.test(texte) && !/<cp:lastModifiedBy>[^<]/.test(texte));
  });
});

describe('Classeur : contenu des cases', () => {
  it('textes partagés, textes en ligne, résultats de formules, booléens, erreurs, cases sans référence', () => {
    const lu = K.lire(classeur([{
      nom: 'Feuil1',
      xml: '<row r="2"><c r="B2" t="s"><v>0</v></c><c r="D2" t="s"><v>1</v></c><c r="E2" t="s"><v>2</v></c></row>' +
        '<row r="3"><c r="A3" t="inlineStr"><is><t>en ligne</t></is></c><c r="B3" t="str"><f>A1&amp;"x"</f><v>R&amp;D</v></c>' +
        '<c r="C3" t="b"><v>1</v></c><c r="D3" t="e"><v>#DIV/0!</v></c><c r="E3"><f>1/3</f><v>0.33333333333333331</v></c></row>' +
        '<row><c><v>1</v></c><c><v>2</v></c><c r="F4" s="3"/></row>'
    }], '<si><t>Compte &amp; libellé</t></si><si><r><rPr><b/></rPr><t>Solde </t></r><r><t xml:space="preserve">fin</t></r><rPh><t>phonétique</t></rPh></si>' +
      '<si><t>ligne 1_x000D_\nligne 2 &#233;&#x20AC;</t></si>'));
    assert.equal(lu.ok, true);
    assert.deepEqual(lu.lignes, [
      [],
      ['', 'Compte & libellé', '', 'Solde fin', 'ligne 1\nligne 2 é€'],
      ['en ligne', 'R&D', 'VRAI', '#DIV/0!', '0,333333333333333'],
      ['1', '2']
    ]);
    assert.deepEqual([lu.colonnes, lu.lignesVides], [5, 1]);
  });

  it('balises avec préfixe (classeurs créés par d’autres logiciels) et archive non compressée', () => {
    const fichiers = {
      'xl/workbook.xml': '<x:workbook xmlns:x="m" xmlns:rel="r"><x:sheets><x:sheet rel:id="a1" name="Données &amp; co" sheetId="7"/></x:sheets></x:workbook>',
      'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Target="/xl/feuilles/une.xml" Id="a1"/></Relationships>',
      'xl/feuilles/une.xml': '<x:worksheet xmlns:x="m"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>411000</x:t></x:is></x:c>' +
        '<x:c r="B1"><x:v>12.5</x:v></x:c></x:row></x:sheetData></x:worksheet>'
    };
    const lu = K.lire(zip(fichiers, { compresser: false }));
    assert.equal(lu.ok, true);
    assert.equal(lu.feuille, 'Données & co');
    assert.deepEqual(lu.lignes, [['411000', '12,5']]);
  });

  it('lit la première feuille visible qui contient des données', () => {
    const lu = K.lire(classeur([
      { nom: 'Cachée', cachee: true, xml: '<row r="1"><c r="A1"><v>1</v></c></row>' },
      { nom: 'Vide', xml: '' },
      { nom: 'Balance', xml: '<row r="1"><c r="A1"><v>2</v></c></row>' },
      { nom: 'Autre', xml: '<row r="1"><c r="A1"><v>3</v></c></row>' }
    ]));
    assert.deepEqual([lu.ok, lu.feuille, lu.nbFeuilles, lu.lignes[0][0]], [true, 'Balance', 4, '2']);
  });

  it('saute les feuilles qui ne sont pas une balance', () => {
    const ligne = (r, a, b, c) => '<row r="' + r + '">' + [a, b, c].map((v, j) =>
      '<c r="' + 'ABC'[j] + r + '" t="inlineStr"><is><t>' + v + '</t></is></c>').join('') + '</row>';
    const balance = (solde) => ligne(1, 'Compte', 'Libellé', 'Solde') + ligne(2, '101000', 'Capital', '-' + solde) +
      ligne(3, '521000', 'Banque', solde) + ligne(4, '571000', 'Caisse', '5') + ligne(5, '601000', 'Achats', '7');
    const garde = { nom: 'Garde', xml: ligne(1, 'Dossier', 'Exercice', '2026') };
    const lu = K.lire(classeur([garde, { nom: 'Cachée', cachee: true, xml: balance('1') },
      { nom: 'Balance', xml: balance('10') }, { nom: 'N-1', xml: balance('20') }]), R.ressembleABalance);
    assert.deepEqual([lu.feuille, lu.reconnue, lu.nbFeuilles, lu.lignes[2][2]], ['Balance', true, 4, '10']);
    // Aucune balance : la première feuille qui contient des données, comme avant.
    const sans = K.lire(classeur([garde, { nom: 'Notes', xml: ligne(1, 'a', 'b', 'c') }]), R.ressembleABalance);
    assert.deepEqual([sans.ok, sans.feuille, sans.reconnue], [true, 'Garde', false]);
  });

  it('relit le fichier Excel produit par la revue elle-même', () => {
    const b = { comptes: [{ ligne: 1, numero: '521000', intitule: 'Banque « A » & co', solde: -1250.5, illisible: false }] };
    const regles = R.lireReferentiel([['Règle', 'Comptes', 'Contrôle'], ['B1', '52', 'Solde débiteur']]).regles;
    const fichier = Buffer.concat(R.genererXlsx(R.appliquer(b, regles), regles, {}).map((m) => Buffer.from(m)));
    const lu = K.lire(octets(fichier));
    assert.deepEqual([lu.ok, lu.feuille, lu.nbFeuilles], [true, 'Synthèse', 4]);
    assert.equal(lu.lignes[0][0], 'Revue d\'analyse des comptes');
    assert.deepEqual(lu.lignes[8], ['Anomalies signalées', '1']);
  });
});

describe('Classeur : fichiers refusés', () => {
  const refus = (o) => {
    const lu = K.lire(o);
    assert.equal(lu.ok, false);
    return lu.erreur;
  };

  it('ancien format .xls ou classeur protégé par mot de passe', () => {
    const ancien = octets([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0]);
    assert.equal(K.nature(ancien), 'ancien');
    assert.equal(refus(ancien), 'classeur-ancien');
  });

  it('fichier texte, fichier vide, archive qui n’est pas un classeur', () => {
    assert.equal(K.nature(octets(Buffer.from('Compte;Solde\n401;12'))), null);
    assert.equal(K.nature(octets([])), null);
    assert.equal(refus(octets(Buffer.from('Compte;Solde\n401;12'))), 'classeur');
    assert.equal(K.nature(zip({ 'mimetype': 'application/vnd.oasis.opendocument.spreadsheet' })), 'zip');
    assert.equal(refus(zip({ 'mimetype': 'application/vnd.oasis.opendocument.spreadsheet' })), 'classeur-format');
  });

  it('classeur sans donnée', () => {
    assert.equal(refus(classeur([{ nom: 'Feuil1', xml: '' }, { nom: 'Feuil2', xml: '<row r="1"><c r="A1" s="1"/></row>' }])), 'classeur-vide');
  });

  it('classeur abîmé : jamais de lecture partielle', () => {
    const bon = classeur([{ nom: 'Feuil1', xml: '<row r="1"><c r="A1"><v>12345</v></c></row>'.repeat(50) }]);
    assert.equal(K.lire(bon).ok, true);
    assert.equal(refus(classeur([{ nom: 'Feuil1', xml: '<row r="1"><c r="A1"><v>12345</v></c></row>'.repeat(50) }], null, { abimer: 'xl/worksheets/f1.xml' })), 'classeur');
    assert.equal(refus(bon.subarray(0, bon.length - 30)), 'classeur');
    // Somme de contrôle fausse dans une archive non compressée (un chiffre changé dans la feuille).
    const stocke = classeur([{ nom: 'Feuil1', xml: '<row r="1"><c r="A1"><v>12345</v></c></row>' }], null, { compresser: false });
    const copie = Buffer.from(stocke);
    copie[copie.indexOf('12345')] = 0x39;
    assert.equal(refus(octets(copie)), 'classeur');
  });
});
