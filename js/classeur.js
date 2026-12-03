/*
 * classeur.js — Lecture d'un classeur Excel (.xlsx)
 *
 * Une balance est souvent un classeur Excel. Ce fichier lit la première
 * feuille d'un .xlsx et la rend sous la forme d'un tableau de textes, comme
 * conversion.js le fait pour un fichier texte : la case B4 du classeur est
 * lignes[3][1]. Tout se passe dans le navigateur, sans rien envoyer.
 *
 * Un .xlsx est une archive ZIP de fichiers XML compressés : il faut donc
 * ouvrir l'archive, décompresser (algorithme « deflate ») et lire le XML.
 * Chaque fichier décompressé est vérifié avec sa somme de contrôle (CRC-32) :
 * une erreur de lecture donne un refus, jamais un montant faux.
 *
 * Limites voulues : seules les valeurs sont lues (pas les formats de date :
 * une date saisie comme telle apparaît sous forme de nombre), et l'ancien
 * format .xls n'est pas lu.
 *
 * Fonctions pures, utilisables dans le navigateur (objet global
 * « LectureClasseur ») comme dans Node.js (require).
 */
(function (racine, fabrique) {
  'use strict';
  var api = fabrique();
  if (typeof module === 'object' && module !== null && module.exports) {
    module.exports = api;
  } else {
    racine.LectureClasseur = api;
  }
}(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // Taille maximale d'un fichier de l'archive une fois décompressé : protège
  // la mémoire du navigateur contre une archive piégée.
  var TAILLE_MAX_DECOMPRESSEE = 80 * 1024 * 1024;
  var MAX_LIGNES = 1048576;   // limites d'une feuille Excel
  var MAX_COLONNES = 16384;

  function Refus(code) {
    this.code = code;
  }

  function refuser(code) {
    throw new Refus(code);
  }

  /* ------------------------------------------------------------------ */
  /* Décompression « deflate » (RFC 1951)                               */
  /* ------------------------------------------------------------------ */

  var LONGUEUR_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  var LONGUEUR_BITS = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  var DISTANCE_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097,
    6145, 8193, 12289, 16385, 24577];
  var DISTANCE_BITS = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
  var ORDRE_LONGUEURS = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  // Table de décodage d'un code de Huffman « canonique » : nombre de codes
  // par longueur, et symboles rangés dans l'ordre des codes.
  function tableHuffman(longueurs, debut, nombre) {
    var parLongueur = new Uint16Array(16);
    var symboles = new Uint16Array(nombre);
    var i;
    for (i = 0; i < nombre; i++) parLongueur[longueurs[debut + i]]++;
    parLongueur[0] = 0;
    var places = 1;
    for (i = 1; i < 16; i++) {
      places = places * 2 - parLongueur[i];
      if (places < 0) refuser('classeur'); // plus de codes que de places
    }
    var rangs = new Uint16Array(16);
    for (i = 1; i < 15; i++) rangs[i + 1] = rangs[i] + parLongueur[i];
    for (i = 0; i < nombre; i++) {
      var longueur = longueurs[debut + i];
      if (longueur !== 0) symboles[rangs[longueur]++] = i;
    }
    return { parLongueur: parLongueur, symboles: symboles };
  }

  var tablesFixes = null;

  function tablesDesBlocsFixes() {
    if (!tablesFixes) {
      var longueurs = new Uint8Array(288 + 30);
      var i;
      for (i = 0; i < 144; i++) longueurs[i] = 8;
      for (; i < 256; i++) longueurs[i] = 9;
      for (; i < 280; i++) longueurs[i] = 7;
      for (; i < 288; i++) longueurs[i] = 8;
      for (; i < 318; i++) longueurs[i] = 5;
      tablesFixes = { litteraux: tableHuffman(longueurs, 0, 288), distances: tableHuffman(longueurs, 288, 30) };
    }
    return tablesFixes;
  }

  // Décompresse « donnees » ; « taille » est la taille annoncée du résultat.
  function decompresser(donnees, taille) {
    var sortie = new Uint8Array(taille);
    var ecrits = 0;
    var position = 0;
    var tampon = 0;
    var nbBits = 0;

    function bits(nombre) {
      while (nbBits < nombre) {
        if (position >= donnees.length) refuser('classeur');
        tampon |= donnees[position++] << nbBits;
        nbBits += 8;
      }
      var valeur = tampon & ((1 << nombre) - 1);
      tampon >>>= nombre;
      nbBits -= nombre;
      return valeur;
    }

    function symbole(table) {
      var code = 0;
      var premier = 0;
      var rang = 0;
      for (var longueur = 1; longueur <= 15; longueur++) {
        if (nbBits === 0) {
          if (position >= donnees.length) refuser('classeur');
          tampon = donnees[position++];
          nbBits = 8;
        }
        code |= tampon & 1;
        tampon >>>= 1;
        nbBits--;
        var nombre = table.parLongueur[longueur];
        if (code - nombre < premier) return table.symboles[rang + (code - premier)];
        rang += nombre;
        premier = (premier + nombre) << 1;
        code <<= 1;
      }
      return refuser('classeur');
    }

    function blocCompresse(litteraux, distances) {
      for (;;) {
        var s = symbole(litteraux);
        if (s < 256) {
          if (ecrits >= taille) refuser('classeur');
          sortie[ecrits++] = s;
        } else if (s === 256) {
          return;
        } else {
          s -= 257;
          if (s >= 29) refuser('classeur');
          var longueur = LONGUEUR_BASE[s] + bits(LONGUEUR_BITS[s]);
          var d = symbole(distances);
          if (d >= 30) refuser('classeur');
          var distance = DISTANCE_BASE[d] + bits(DISTANCE_BITS[d]);
          if (distance > ecrits || ecrits + longueur > taille) refuser('classeur');
          for (var k = 0; k < longueur; k++, ecrits++) sortie[ecrits] = sortie[ecrits - distance];
        }
      }
    }

    function blocDynamique() {
      var nbLitteraux = bits(5) + 257;
      var nbDistances = bits(5) + 1;
      var nbCodes = bits(4) + 4;
      if (nbLitteraux > 286 || nbDistances > 30) refuser('classeur');
      var longueurs = new Uint8Array(286 + 30);
      var i;
      for (i = 0; i < nbCodes; i++) longueurs[ORDRE_LONGUEURS[i]] = bits(3);
      var codes = tableHuffman(longueurs, 0, 19);
      longueurs = new Uint8Array(286 + 30);
      i = 0;
      while (i < nbLitteraux + nbDistances) {
        var s = symbole(codes);
        if (s < 16) {
          longueurs[i++] = s;
        } else {
          var valeur = 0;
          var repetitions;
          if (s === 16) {
            if (i === 0) refuser('classeur');
            valeur = longueurs[i - 1];
            repetitions = 3 + bits(2);
          } else if (s === 17) {
            repetitions = 3 + bits(3);
          } else {
            repetitions = 11 + bits(7);
          }
          if (i + repetitions > nbLitteraux + nbDistances) refuser('classeur');
          while (repetitions--) longueurs[i++] = valeur;
        }
      }
      if (longueurs[256] === 0) refuser('classeur'); // pas de marque de fin de bloc
      blocCompresse(tableHuffman(longueurs, 0, nbLitteraux), tableHuffman(longueurs, nbLitteraux, nbDistances));
    }

    var dernier;
    do {
      dernier = bits(1);
      var type = bits(2);
      if (type === 0) {
        // Bloc non compressé : il commence à l'octet suivant.
        tampon = 0;
        nbBits = 0;
        if (position + 4 > donnees.length) refuser('classeur');
        var longueur = donnees[position] | (donnees[position + 1] << 8);
        var controle = donnees[position + 2] | (donnees[position + 3] << 8);
        position += 4;
        if ((longueur ^ 0xFFFF) !== controle || position + longueur > donnees.length || ecrits + longueur > taille) refuser('classeur');
        sortie.set(donnees.subarray(position, position + longueur), ecrits);
        position += longueur;
        ecrits += longueur;
      } else if (type === 1) {
        var fixes = tablesDesBlocsFixes();
        blocCompresse(fixes.litteraux, fixes.distances);
      } else if (type === 2) {
        blocDynamique();
      } else {
        refuser('classeur');
      }
    } while (!dernier);
    if (ecrits !== taille) refuser('classeur');
    return sortie;
  }

  /* ------------------------------------------------------------------ */
  /* Archive ZIP                                                        */
  /* ------------------------------------------------------------------ */

  var tableCrc = null;

  function crc32(octets) {
    var i;
    if (!tableCrc) {
      tableCrc = new Uint32Array(256);
      for (i = 0; i < 256; i++) {
        var c = i;
        for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
        tableCrc[i] = c >>> 0;
      }
    }
    var crc = 0xFFFFFFFF;
    for (i = 0; i < octets.length; i++) crc = tableCrc[(crc ^ octets[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function mot16(o, p) {
    return o[p] | (o[p + 1] << 8);
  }

  function mot32(o, p) {
    return (o[p] | (o[p + 1] << 8) | (o[p + 2] << 16) | (o[p + 3] << 24)) >>> 0;
  }

  // Nature du fichier d'après ses premiers octets : 'zip' (un .xlsx en est
  // un), 'ancien' (ancien format .xls, ou classeur protégé par mot de passe)
  // ou null (autre chose : un fichier texte, par exemple).
  function nature(octets) {
    if (!octets || octets.length < 4) return null;
    if (octets[0] === 0x50 && octets[1] === 0x4B && (octets[2] === 3 || octets[2] === 5) && (octets[3] === 4 || octets[3] === 6)) return 'zip';
    if (octets[0] === 0xD0 && octets[1] === 0xCF && octets[2] === 0x11 && octets[3] === 0xE0) return 'ancien';
    return null;
  }

  // Sommaire de l'archive : { nom: { methode, compresse, taille, crc, position } }.
  function sommaire(octets) {
    var fin = -1;
    for (var p = octets.length - 22; p >= 0 && p >= octets.length - 22 - 65535; p--) {
      if (octets[p] === 0x50 && octets[p + 1] === 0x4B && octets[p + 2] === 5 && octets[p + 3] === 6) {
        fin = p;
        break;
      }
    }
    if (fin < 0) refuser('classeur');
    var nombre = mot16(octets, fin + 10);
    var position = mot32(octets, fin + 16);
    var entrees = {};
    for (var i = 0; i < nombre; i++) {
      if (position + 46 > octets.length || mot32(octets, position) !== 0x02014B50) refuser('classeur');
      var longueurNom = mot16(octets, position + 28);
      var nom = new TextDecoder('utf-8').decode(octets.subarray(position + 46, position + 46 + longueurNom));
      entrees[nom.replace(/\\/g, '/').replace(/^\/+/, '')] = {
        chiffre: (mot16(octets, position + 8) & 1) === 1,
        methode: mot16(octets, position + 10),
        crc: mot32(octets, position + 16),
        compresse: mot32(octets, position + 20),
        taille: mot32(octets, position + 24),
        position: mot32(octets, position + 42)
      };
      position += 46 + longueurNom + mot16(octets, position + 30) + mot16(octets, position + 32);
    }
    return entrees;
  }

  // Contenu d'un fichier de l'archive, décompressé et vérifié.
  function extraire(octets, entree) {
    if (entree.chiffre) refuser('classeur-ancien');
    if (entree.taille > TAILLE_MAX_DECOMPRESSEE) refuser('classeur-trop-gros');
    var p = entree.position;
    if (p + 30 > octets.length || mot32(octets, p) !== 0x04034B50) refuser('classeur');
    var debut = p + 30 + mot16(octets, p + 26) + mot16(octets, p + 28);
    if (debut + entree.compresse > octets.length) refuser('classeur');
    var brut = octets.subarray(debut, debut + entree.compresse);
    var contenu;
    if (entree.methode === 0) {
      if (entree.compresse !== entree.taille) refuser('classeur');
      contenu = brut;
    } else if (entree.methode === 8) {
      contenu = decompresser(brut, entree.taille);
    } else {
      return refuser('classeur');
    }
    if (crc32(contenu) !== entree.crc) refuser('classeur');
    return contenu;
  }

  /* ------------------------------------------------------------------ */
  /* XML du classeur                                                    */
  /* ------------------------------------------------------------------ */

  // Les balises peuvent porter un préfixe (« x:row ») selon le logiciel.
  var P = '(?:[A-Za-z_][\\w.-]*:)?';

  function texteXml(octets) {
    var debut = (octets[0] === 0xEF && octets[1] === 0xBB && octets[2] === 0xBF) ? 3 : 0;
    return new TextDecoder('utf-8').decode(debut ? octets.subarray(debut) : octets);
  }

  var ENTITES = { lt: '<', gt: '>', quot: '"', apos: '\'', amp: '&' };

  function caractere(code) {
    if (!(code > 0 && code <= 0x10FFFF) || (code >= 0xD800 && code <= 0xDFFF)) return '\uFFFD';
    return String.fromCodePoint(code);
  }

  function entites(texte) {
    if (texte.indexOf('&') === -1) return texte;
    return texte.replace(/&(?:#(\d+)|#x([0-9a-fA-F]+)|(lt|gt|quot|apos|amp));/g, function (tout, decimal, hexa, nom) {
      if (nom) return ENTITES[nom];
      return caractere(decimal ? parseInt(decimal, 10) : parseInt(hexa, 16));
    });
  }

  // Texte d'une case : Excel écrit les caractères spéciaux « _x000D_ ».
  function texteCase(texte) {
    var t = entites(texte);
    if (t.indexOf('_x') !== -1) {
      t = t.replace(/_x([0-9A-Fa-f]{4})_/g, function (tout, hexa) { return caractere(parseInt(hexa, 16)); });
    }
    return t.replace(/\r\n?/g, '\n').trim();
  }

  function attribut(balise, nom) {
    var m = new RegExp('(?:^|\\s)' + nom + '\\s*=\\s*(?:"([^"]*)"|\'([^\']*)\')').exec(balise);
    return m ? entites(m[1] !== undefined ? m[1] : m[2]) : null;
  }

  // Texte d'un élément « chaîne » (<si> ou <is>) : ses morceaux <t>, sans les
  // indications de prononciation (<rPh>).
  var PRONONCIATION = new RegExp('<' + P + 'rPh\\b[\\s\\S]*?</' + P + 'rPh>', 'g');
  var MORCEAU_TEXTE = new RegExp('<' + P + 't(?:\\s[^>]*)?>([^<]*)</' + P + 't>', 'g');

  function texteDeChaine(xml) {
    var sortie = '';
    var m;
    var net = xml.indexOf('rPh') === -1 ? xml : xml.replace(PRONONCIATION, '');
    MORCEAU_TEXTE.lastIndex = 0;
    while ((m = MORCEAU_TEXTE.exec(net)) !== null) sortie += m[1];
    return sortie;
  }

  function lireChaines(xml) {
    var chaines = [];
    var motif = new RegExp('<' + P + 'si(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</' + P + 'si>)', 'g');
    var m;
    while ((m = motif.exec(xml)) !== null) chaines.push(m[1] ? texteCase(texteDeChaine(m[1])) : '');
    return chaines;
  }

  // Nombre tel qu'Excel l'affiche, avec la virgule française, sans les
  // décimales parasites du calcul binaire (0,30000000000000004).
  function texteNombre(brut) {
    var n = Number(brut);
    if (brut === '' || !isFinite(n)) return brut;
    var texte = String(parseFloat(n.toPrecision(15)));
    if (/e/i.test(texte)) texte = Math.abs(n) < 1 ? n.toFixed(15).replace(/\.?0+$/, '') : brut;
    return texte.replace('.', ',');
  }

  // « BC12 » → colonne 54 (à partir de 0) ; -1 si la référence est illisible.
  function colonneDe(lettres) {
    var n = 0;
    for (var i = 0; i < lettres.length; i++) n = n * 26 + (lettres.charCodeAt(i) - 64);
    return n - 1;
  }

  function lireFeuille(xml, chaines) {
    var lignes = [];
    var colonnes = 0;
    var cases = 0;
    var longueurMax = 0;
    var motifLigne = new RegExp('<' + P + 'row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + P + 'row>)', 'g');
    var motifCase = new RegExp('<' + P + 'c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + P + 'c>)', 'g');
    var motifValeur = new RegExp('<' + P + 'v(?:\\s[^>]*)?>([^<]*)</' + P + 'v>');
    var motifTexte = new RegExp('<' + P + 'is(?:\\s[^>]*)?>([\\s\\S]*?)</' + P + 'is>');
    var numeroLigne = 0;
    var l;
    var c;
    while ((l = motifLigne.exec(xml)) !== null) {
      var r = attribut(l[1], 'r');
      numeroLigne = r && /^\d+$/.test(r) ? parseInt(r, 10) : numeroLigne + 1;
      if (numeroLigne < 1 || numeroLigne > MAX_LIGNES || !l[2]) continue;
      var ligne = null;
      var colonne = -1;
      motifCase.lastIndex = 0;
      while ((c = motifCase.exec(l[2])) !== null) {
        var reference = /^([A-Z]{1,3})\d+$/.exec(attribut(c[1], 'r') || '');
        colonne = reference ? colonneDe(reference[1]) : colonne + 1;
        if (!c[2] || colonne < 0 || colonne >= MAX_COLONNES) continue;
        var type = attribut(c[1], 't');
        var v = motifValeur.exec(c[2]);
        var texte = '';
        if (type === 'inlineStr') {
          var is = motifTexte.exec(c[2]);
          texte = is ? texteCase(texteDeChaine(is[1])) : '';
        } else if (v) {
          if (type === 's') texte = chaines[parseInt(v[1], 10)] || '';
          else if (type === 'b') texte = v[1] === '1' ? 'VRAI' : 'FAUX';
          else if (type === 'str' || type === 'e' || type === 'd') texte = texteCase(v[1]);
          else texte = texteNombre(v[1].trim());
        }
        if (texte === '') continue;
        if (!ligne) ligne = [];
        while (ligne.length < colonne) ligne.push('');
        ligne[colonne] = texte;
        cases++;
        if (texte.length > longueurMax) longueurMax = texte.length;
      }
      if (!ligne) continue;
      while (lignes.length < numeroLigne) lignes.push([]);
      lignes[numeroLigne - 1] = ligne;
      if (ligne.length > colonnes) colonnes = ligne.length;
    }
    return { lignes: lignes, colonnes: colonnes, cases: cases, longueurMax: longueurMax };
  }

  // Les feuilles du classeur, dans l'ordre des onglets : { nom, chemin, cachee }.
  function listerFeuilles(entrees, octets) {
    if (!entrees['xl/workbook.xml']) refuser('classeur-format');
    var classeur = texteXml(extraire(octets, entrees['xl/workbook.xml']));
    var cibles = {};
    if (entrees['xl/_rels/workbook.xml.rels']) {
      var liens = texteXml(extraire(octets, entrees['xl/_rels/workbook.xml.rels']));
      var motifLien = new RegExp('<' + P + 'Relationship\\b([^>]*?)/?>', 'g');
      var m;
      while ((m = motifLien.exec(liens)) !== null) {
        var id = attribut(m[1], 'Id');
        var cible = attribut(m[1], 'Target');
        if (id && cible) cibles[id] = cible.charAt(0) === '/' ? cible.slice(1) : 'xl/' + cible;
      }
    }
    var feuilles = [];
    var motifFeuille = new RegExp('<' + P + 'sheet\\b([^>]*?)/?>', 'g');
    var f;
    while ((f = motifFeuille.exec(classeur)) !== null) {
      var lien = attribut(f[1], '[A-Za-z_][\\w.-]*:id');
      var etat = attribut(f[1], 'state');
      feuilles.push({
        nom: attribut(f[1], 'name') || '',
        chemin: (lien && cibles[lien]) || 'xl/worksheets/sheet' + (feuilles.length + 1) + '.xml',
        cachee: etat === 'hidden' || etat === 'veryHidden'
      });
    }
    return feuilles;
  }

  /* ------------------------------------------------------------------ */
  /* Fonction principale                                                */
  /* ------------------------------------------------------------------ */

  // Lit la première feuille visible que « convient(lignes) » accepte ; à défaut
  // (ou sans cette fonction), la première qui contient quelque chose.
  // Renvoie { ok: true, lignes, colonnes, lignesVides, longueurMax, feuille,
  // nbFeuilles, reconnue } ou { ok: false, erreur } avec, pour « erreur » :
  //   'classeur-ancien'    ancien format .xls, ou classeur protégé par mot de passe
  //   'classeur-format'    archive qui n'est pas un classeur .xlsx (.xlsb, .ods…)
  //   'classeur-vide'      aucune feuille visible ne contient de données
  //   'classeur-trop-gros' feuille trop volumineuse
  //   'classeur'           fichier abîmé ou illisible
  function lire(octets, convient) {
    try {
      var premiere = null;
      var sorte = nature(octets);
      if (sorte === 'ancien') refuser('classeur-ancien');
      if (sorte !== 'zip') refuser('classeur');
      var entrees = sommaire(octets);
      var feuilles = listerFeuilles(entrees, octets);
      var chaines = entrees['xl/sharedStrings.xml'] ? lireChaines(texteXml(extraire(octets, entrees['xl/sharedStrings.xml']))) : [];
      var visibles = 0;
      for (var i = 0; i < feuilles.length; i++) {
        if (feuilles[i].cachee || !entrees[feuilles[i].chemin]) continue;
        visibles++;
        var lue = lireFeuille(texteXml(extraire(octets, entrees[feuilles[i].chemin])), chaines);
        if (lue.cases === 0) continue;
        var vides = 0;
        for (var k = 0; k < lue.lignes.length; k++) {
          if (lue.lignes[k].length === 0) vides++;
        }
        var accepte = Boolean(convient && convient(lue.lignes));
        if (premiere && !accepte) continue;
        var sortie = {
          ok: true,
          lignes: lue.lignes,
          colonnes: lue.colonnes,
          lignesVides: vides,
          longueurMax: lue.longueurMax,
          feuille: feuilles[i].nom,
          nbFeuilles: feuilles.length,
          reconnue: accepte
        };
        if (accepte || !convient) return sortie;
        premiere = sortie;
      }
      return premiere || { ok: false, erreur: 'classeur-vide' };
    } catch (e) {
      if (e instanceof Refus) return { ok: false, erreur: e.code };
      // Mémoire insuffisante, par exemple.
      return { ok: false, erreur: 'classeur' };
    }
  }

  return {
    nature: nature,
    lire: lire,
    // Exposés pour les tests.
    decompresser: function (donnees, taille) {
      try {
        return decompresser(donnees, taille);
      } catch (e) {
        return null;
      }
    },
    crc32: crc32,
    texteNombre: texteNombre
  };
}));
