/*
 * revue.js — Revue d'analyse des comptes
 *
 * À partir d'une balance (tableau lu dans un fichier texte ou dans un
 * classeur Excel) et d'un référentiel de règles : lecture des comptes, de
 * leurs soldes et de leurs mouvements, application des règles à chaque
 * compte, et création d'un fichier Excel (.xlsx) qui liste les comptes revus,
 * les anomalies signalées et la règle concernée, avec le document d'où vient
 * cette règle.
 *
 * Principe : ce moteur ne contient AUCUNE règle de revue, seulement des
 * mécanismes (sens d'un solde, solde nul, plafond, compte sans mouvement,
 * solde d'ouverture non apuré, équilibre). Les seuls contrôles appliqués sont
 * ceux du référentiel fourni, tiré des documents qui font foi (celui du site
 * est dans regles-revue.js). Un contrôle que la balance ne permet pas de
 * faire est listé comme « à réaliser par le réviseur », jamais deviné.
 * L'outil signale, il ne corrige rien.
 *
 * Fonctions pures, comme conversion.js et tcd.js : aucun accès au réseau ni
 * à la page. Utilisable dans le navigateur (objet global « RevueComptes »)
 * comme dans Node.js (require).
 */
(function (racine, fabrique) {
  'use strict';
  var dansNode = typeof module === 'object' && module !== null && module.exports;
  var api = fabrique(dansNode ? require('./tcd.js') : racine.TableauCroise);
  if (dansNode) {
    module.exports = api;
  } else {
    racine.RevueComptes = api;
  }
}(typeof globalThis !== 'undefined' ? globalThis : this, function (T) {
  'use strict';

  if (!T || !T.outils) return null; // tcd.js n'a pas pu être chargé

  var O = T.outils;
  var cellule = O.cellule;

  /* ------------------------------------------------------------------ */
  /* Réglages                                                           */
  /* ------------------------------------------------------------------ */

  // Écart d'arrondi toléré (un demi-centime) : ce n'est pas une règle de
  // revue, seulement la précision des montants lus.
  var TOLERANCE = 0.005;

  // Un numéro de compte : commence par un chiffre, au moins trois caractères,
  // lettres admises (comptes auxiliaires : « 401000CEE »).
  var COMPTE = /^[0-9][0-9A-Z]{2,19}$/;

  // Les contrôles que le référentiel peut demander. Ce ne sont que des
  // mécanismes : aucun n'est appliqué sans une règle du référentiel.
  var CONTROLES = {
    debiteur: 'Solde débiteur attendu',
    crediteur: 'Solde créditeur attendu',
    nul: 'Solde nul attendu',
    maximum: 'Solde plafonné',
    sansMouvement: 'Compte sans mouvement',
    ouvertureDebit: 'Solde débiteur d\'ouverture non apuré',
    ouvertureCredit: 'Solde créditeur d\'ouverture non apuré',
    equilibre: 'Équilibre de la balance',
    manuel: 'À réaliser par le réviseur'
  };

  // Ce que la balance doit contenir pour qu'un contrôle soit possible.
  var BESOINS = {
    sansMouvement: { mouvements: true },
    ouvertureDebit: { ouverture: true, mouvements: true },
    ouvertureCredit: { ouverture: true, mouvements: true }
  };

  // État d'une règle pour une balance donnée.
  var ETATS = {
    'appliquee': 'Appliquée',
    'manuel': 'À réaliser par le réviseur (hors outil)',
    'sans-mouvements': 'Non applicable à cette balance : pas de colonnes de mouvements',
    'sans-ouverture': 'Non applicable à cette balance : pas de colonnes de soldes d\'ouverture',
    'partielle': 'Non applicable à cette balance : elle ne contient qu\'une classe de comptes (balance auxiliaire ou partielle)'
  };

  var RESULTATS = {
    'anomalie': 'Anomalie signalée',
    'sans-anomalie': 'Aucune anomalie signalée',
    'hors-regles': 'Aucune règle applicable',
    'illisible': 'Non revu : montant illisible'
  };

  /* ------------------------------------------------------------------ */
  /* Petits utilitaires                                                 */
  /* ------------------------------------------------------------------ */

  function sansAccents(texte) {
    return String(texte).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  }

  function arrondir(n) {
    var r = Math.round(n * 100) / 100;
    return r === 0 ? 0 : r; // pas de « -0 »
  }

  function montant(n) {
    return T.formaterValeur(Math.abs(n), 'decimal');
  }

  function sens(solde) {
    if (solde > TOLERANCE) return 'débiteur';
    if (solde < -TOLERANCE) return 'créditeur';
    return 'nul';
  }

  // « 401 000 » → « 401000 » ; renvoie null si ce n'est pas un numéro de compte.
  function numeroCompte(texte) {
    var t = String(texte === null || texte === undefined ? '' : texte).replace(/[\s  ]+/g, '').toUpperCase();
    return COMPTE.test(t) ? t : null;
  }

  var MARQUE_SENS = /^(.*\d)\s*(DB|DT|CR|CT|D|C)\.?$/i;

  // Lit un montant de balance. Une case vide vaut zéro. Un sens écrit après
  // le montant (« 1 250,00 C ») donne son signe : débit positif, crédit négatif.
  // Renvoie null si la case contient autre chose qu'un montant.
  function lireMontant(texte) {
    var t = String(texte === null || texte === undefined ? '' : texte).trim();
    if (t === '') return { valeur: 0, vide: true };
    var n = T.lireNombre(t);
    if (n && !n.pourcent) return { valeur: n.valeur, vide: false };
    var m = MARQUE_SENS.exec(t);
    if (m) {
      n = T.lireNombre(m[1]);
      if (n && !n.pourcent) {
        var credit = /^c/i.test(m[2]);
        return { valeur: credit ? -Math.abs(n.valeur) : Math.abs(n.valeur), vide: false };
      }
    }
    return null;
  }

  function nbColonnes(lignes) {
    var nb = 0;
    for (var i = 0; i < lignes.length; i++) {
      if (lignes[i].length > nb) nb = lignes[i].length;
    }
    return nb;
  }

  function ligneVide(ligne) {
    for (var j = 0; j < ligne.length; j++) {
      if (cellule(ligne, j) !== '') return false;
    }
    return true;
  }

  /* ------------------------------------------------------------------ */
  /* Balance : reconnaissance des colonnes                              */
  /* ------------------------------------------------------------------ */

  // Période dont parle un titre de colonne : 'debut' (soldes d'ouverture),
  // 'mvt' (mouvements), 'fin' (soldes de clôture) ou null.
  function periodeDe(nom) {
    if (/\bfin\b|cloture|final/.test(nom)) return 'fin';
    if (/debut|ouverture|initial|a nouveau|a-nouveau|anterieur|precedent|report/.test(nom)) return 'debut';
    if (/mouvement|mvt|periode/.test(nom)) return 'mvt';
    if (/solde/.test(nom)) return 'fin';
    return null;
  }

  // Devine le rôle des colonnes de la balance : numéro de compte, intitulé,
  // débit et crédit des soldes de clôture (ou solde dans une seule colonne)
  // et, si la balance les donne, soldes d'ouverture et mouvements.
  // -1 : colonne absente.
  function detecterColonnes(lignes) {
    var nb = nbColonnes(lignes);
    var i;
    var j;
    var v;
    var sortie = {
      compte: -1, intitule: -1, debit: -1, credit: -1, solde: -1,
      debutDebit: -1, debutCredit: -1, mvtDebit: -1, mvtCredit: -1,
      entetes: [], nbColonnes: nb
    };
    for (j = 0; j < nb; j++) sortie.entetes.push('');
    if (nb === 0) return sortie;

    // Colonne des numéros de compte : la première dont la plupart des cases
    // sont des numéros de compte.
    var remplies = [];
    var comptes = [];
    for (j = 0; j < nb; j++) {
      remplies.push(0);
      comptes.push(0);
    }
    for (i = 0; i < lignes.length; i++) {
      for (j = 0; j < nb; j++) {
        v = cellule(lignes[i], j);
        if (v === '') continue;
        remplies[j]++;
        if (numeroCompte(v)) comptes[j]++;
      }
    }
    var meilleur = 0;
    for (j = 0; j < nb; j++) {
      if (comptes[j] > 0 && comptes[j] >= 0.6 * remplies[j]) {
        sortie.compte = j;
        break;
      }
      if (comptes[j] > meilleur) meilleur = comptes[j];
    }
    if (sortie.compte === -1 && meilleur > 0) sortie.compte = comptes.indexOf(meilleur);

    // Titres des colonnes : les lignes juste au-dessus du premier compte
    // (parfois sur deux lignes : « Soldes » au-dessus de « Débit », « Crédit »).
    var premiere = 0;
    if (sortie.compte >= 0) {
      while (premiere < lignes.length && !numeroCompte(cellule(lignes[premiere], sortie.compte))) premiere++;
    }
    if (premiere === lignes.length) premiere = Math.min(1, lignes.length);
    for (i = Math.max(0, premiere - 3); i < premiere; i++) {
      // Une ligne à une seule case est un titre de document, pas un titre de colonne.
      var casesRemplies = 0;
      for (j = 0; j < nb; j++) {
        if (cellule(lignes[i], j) !== '') casesRemplies++;
      }
      if (casesRemplies < 2 && nb > 1) continue;
      for (j = 0; j < nb; j++) {
        v = cellule(lignes[i], j);
        if (v !== '') sortie.entetes[j] = (sortie.entetes[j] ? sortie.entetes[j] + ' ' : '') + v;
      }
    }
    if (sortie.compte === -1) return sortie;

    // Colonnes de montants et colonnes de texte, d'après les lignes de comptes.
    var nbComptes = 0;
    var nombres = [];
    var textes = [];
    var pleines = [];
    for (j = 0; j < nb; j++) {
      nombres.push(0);
      textes.push(0);
      pleines.push(0);
    }
    for (i = premiere; i < lignes.length; i++) {
      if (!numeroCompte(cellule(lignes[i], sortie.compte))) continue;
      nbComptes++;
      for (j = 0; j < nb; j++) {
        v = cellule(lignes[i], j);
        if (v === '') continue;
        pleines[j]++;
        if (lireMontant(v)) nombres[j]++;
        else textes[j]++;
      }
    }
    var numeriques = [];
    var noms = [];
    for (j = 0; j < nb; j++) {
      noms.push(sansAccents(sortie.entetes[j]));
      if (j !== sortie.compte && pleines[j] > 0 && nombres[j] >= 0.6 * pleines[j]) numeriques.push(j);
    }

    // Intitulé : colonne de texte au titre évocateur, sinon la plus remplie.
    var plusDeTexte = 0;
    for (j = 0; j < nb; j++) {
      if (j === sortie.compte || numeriques.indexOf(j) >= 0 || textes[j] === 0) continue;
      if (/libell|intitul|designation|\bnom\b/.test(noms[j])) {
        sortie.intitule = j;
        break;
      }
      if (textes[j] > plusDeTexte) {
        plusDeTexte = textes[j];
        sortie.intitule = j;
      }
    }

    // Montants, d'après les titres. Une balance donne jusqu'à trois paires
    // « Débit / Crédit » : soldes d'ouverture, mouvements, soldes de clôture.
    var estDebit = function (nom) { return /debit/.test(nom) && !/credit/.test(nom); };
    var estCredit = function (nom) { return /credit/.test(nom) && !/debit/.test(nom); };
    var paires = [];
    var soldeSeul = -1;
    var k;
    // Une colonne « Crédit » peut être entièrement vide (aucun solde créditeur,
    // zéros laissés en blanc) : son titre suffit à la reconnaître.
    var montants = [];
    for (j = 0; j < nb; j++) {
      if (numeriques.indexOf(j) >= 0 || (j !== sortie.compte && pleines[j] === 0 && (estDebit(noms[j]) || estCredit(noms[j])))) montants.push(j);
    }
    for (k = 0; k < montants.length; k++) {
      j = montants[k];
      var suivante = k + 1 < montants.length ? montants[k + 1] : -1;
      if (estDebit(noms[j]) && suivante >= 0 && estCredit(noms[suivante])) {
        // Le titre du groupe (« Mouvements ») n'est souvent écrit qu'au-dessus
        // de la première des deux colonnes.
        paires.push({ debit: j, credit: suivante, periode: periodeDe(noms[j] + ' ' + noms[suivante]) });
        k++;
      } else if (/solde/.test(noms[j]) && !estDebit(noms[j]) && !estCredit(noms[j]) && periodeDe(noms[j]) === 'fin') {
        soldeSeul = j;
      }
    }
    var roles = { debut: null, mvt: null, fin: null };
    var libres = [];
    for (k = 0; k < paires.length; k++) {
      var periode = paires[k].periode;
      if (!periode) libres.push(paires[k]);
      else if (periode === 'fin' || !roles[periode]) roles[periode] = paires[k];
    }
    if (!roles.fin && soldeSeul >= 0) sortie.solde = soldeSeul;
    // Paires sans titre parlant : la dernière est celle des soldes de clôture,
    // la précédente celle des mouvements, celle d'avant les soldes d'ouverture.
    var ordre = ['fin', 'mvt', 'debut'];
    for (var o = 0, l = libres.length - 1; o < ordre.length && l >= 0; o++) {
      if (roles[ordre[o]] || (ordre[o] === 'fin' && sortie.solde >= 0)) continue;
      roles[ordre[o]] = libres[l--];
    }
    if (!paires.length && soldeSeul < 0) {
      // Pas de titres parlants : on se fie à la place des colonnes de montants
      // bien remplies.
      var denses = [];
      for (k = 0; k < numeriques.length; k++) {
        if (pleines[numeriques[k]] >= 0.5 * nbComptes) denses.push(numeriques[k]);
      }
      var n = denses.length;
      if (n === 1 || n === 3) {
        sortie.solde = denses[n - 1];
      } else if (n >= 2) {
        roles.fin = { debit: denses[n - 2], credit: denses[n - 1] };
        if (n === 4 || n === 6) roles.mvt = { debit: denses[n - 4], credit: denses[n - 3] };
        if (n === 6) roles.debut = { debit: denses[0], credit: denses[1] };
      }
    }
    if (roles.fin) {
      sortie.debit = roles.fin.debit;
      sortie.credit = roles.fin.credit;
    }
    if (roles.mvt) {
      sortie.mvtDebit = roles.mvt.debit;
      sortie.mvtCredit = roles.mvt.credit;
    }
    if (roles.debut) {
      sortie.debutDebit = roles.debut.debit;
      sortie.debutCredit = roles.debut.credit;
    }
    return sortie;
  }

  /* ------------------------------------------------------------------ */
  /* Balance : lecture des comptes                                      */
  /* ------------------------------------------------------------------ */

  function colonneValide(j, nb) {
    return typeof j === 'number' && j >= 0 && j < nb && Math.floor(j) === j;
  }

  // Lit les comptes de la balance, avec les colonnes indiquées
  // ({ compte, intitule, debit, credit, solde } et, facultatives,
  // { debutDebit, debutCredit, mvtDebit, mvtCredit }). Les soldes sont positifs
  // s'ils sont débiteurs, négatifs s'ils sont créditeurs.
  function lireBalance(lignes, colonnes) {
    var nb = nbColonnes(lignes);
    var c = colonnes || {};
    var paire = function (a, b) { return colonneValide(a, nb) && colonneValide(b, nb) && a !== b; };
    var sortie = {
      comptes: [], ignorees: 0, illisibles: 0, complet: false, ouverture: false, mouvements: false,
      totaux: { debutDebit: 0, debutCredit: 0, mvtDebit: 0, mvtCredit: 0, finDebit: 0, finCredit: 0 }
    };
    var parSolde = colonneValide(c.solde, nb);
    var parDebitCredit = paire(c.debit, c.credit);
    if (!colonneValide(c.compte, nb) || (!parSolde && !parDebitCredit)) return sortie;
    sortie.complet = true;
    sortie.ouverture = paire(c.debutDebit, c.debutCredit);
    sortie.mouvements = paire(c.mvtDebit, c.mvtCredit);
    var avecIntitule = colonneValide(c.intitule, nb);
    var tot = sortie.totaux;
    var ligne;
    var lu = function (j) { return lireMontant(cellule(ligne, j)); };

    for (var i = 0; i < lignes.length; i++) {
      ligne = lignes[i];
      var numero = numeroCompte(cellule(ligne, c.compte));
      var intitule = avecIntitule ? cellule(ligne, c.intitule) : '';
      // Titres, totaux (« Total classe 4 ») et lignes sans numéro de compte.
      if (!numero || O.LIGNE_TOTAL.test(intitule)) {
        if (!ligneVide(ligne)) sortie.ignorees++;
        continue;
      }
      var compte = {
        ligne: i + 1, numero: numero, intitule: intitule, solde: null, illisible: false,
        ouverture: null, mvtDebit: null, mvtCredit: null
      };
      var s = parSolde ? lu(c.solde) : null;
      var d = parSolde ? null : lu(c.debit);
      var k = parSolde ? null : lu(c.credit);
      var od = sortie.ouverture ? lu(c.debutDebit) : null;
      var oc = sortie.ouverture ? lu(c.debutCredit) : null;
      var md = sortie.mouvements ? lu(c.mvtDebit) : null;
      var mc = sortie.mouvements ? lu(c.mvtCredit) : null;
      if ((parSolde ? !s : (!d || !k)) || (sortie.ouverture && (!od || !oc)) || (sortie.mouvements && (!md || !mc))) {
        // Un montant illisible : le compte n'est pas revu, plutôt que revu à moitié.
        compte.illisible = true;
        sortie.illisibles++;
        sortie.comptes.push(compte);
        continue;
      }
      if (parSolde) {
        compte.solde = arrondir(s.valeur);
        if (s.valeur > 0) tot.finDebit += s.valeur;
        else tot.finCredit -= s.valeur;
      } else {
        compte.solde = arrondir(d.valeur - k.valeur);
        tot.finDebit += d.valeur;
        tot.finCredit += k.valeur;
      }
      if (sortie.ouverture) {
        compte.ouverture = arrondir(od.valeur - oc.valeur);
        tot.debutDebit += od.valeur;
        tot.debutCredit += oc.valeur;
      }
      if (sortie.mouvements) {
        compte.mvtDebit = arrondir(md.valeur);
        compte.mvtCredit = arrondir(mc.valeur);
        tot.mvtDebit += md.valeur;
        tot.mvtCredit += mc.valeur;
      }
      sortie.comptes.push(compte);
    }
    var noms = ['debutDebit', 'debutCredit', 'mvtDebit', 'mvtCredit', 'finDebit', 'finCredit'];
    for (var t = 0; t < noms.length; t++) tot[noms[t]] = arrondir(tot[noms[t]]);
    return sortie;
  }

  // Ces lignes sont-elles celles d'une balance ? Il faut une colonne de comptes,
  // des colonnes de solde, et au moins trois comptes lisibles dont un non nul.
  // Sert à choisir la feuille d'un classeur qui en a plusieurs.
  function ressembleABalance(lignes) {
    var balance = lireBalance(lignes, detecterColonnes(lignes));
    var lisibles = balance.comptes.filter(function (c) { return !c.illisible; });
    return balance.complet && lisibles.length >= 3 && balance.illisibles < lisibles.length &&
      lisibles.some(function (c) { return c.solde !== 0; });
  }

  /* ------------------------------------------------------------------ */
  /* Référentiel de règles                                              */
  /* ------------------------------------------------------------------ */

  // Colonnes du fichier de règles, reconnues à leur titre.
  var ROLES = [
    ['sauf', /^(sauf|except|hors|exclu|comptes? exclus)/],
    ['note', /^(precision|note|remarque|commentaire|observation|mise en oeuvre)/],
    ['comptes', /^comptes?\b/],
    ['controle', /^(controle|attendu|sens|type)/],
    ['seuil', /^(seuil|maximum|max\b|plafond|montant)/],
    ['libelle', /^(anomalie|message|libelle|description|intitule|enonce|texte)/],
    ['document', /^(document|source|doc\b)/],
    ['emplacement', /^(reference|page|article|paragraphe|emplacement|section|§)/],
    ['ref', /^(regle|n°|no\b|numero|id\b|code)/]
  ];

  function rolesDesColonnes(ligne) {
    var roles = {};
    for (var j = 0; j < ligne.length; j++) {
      var titre = sansAccents(cellule(ligne, j));
      if (titre === '') continue;
      for (var r = 0; r < ROLES.length; r++) {
        if (roles[ROLES[r][0]] === undefined && ROLES[r][1].test(titre)) {
          roles[ROLES[r][0]] = j;
          break;
        }
      }
    }
    return roles;
  }

  // « solde débiteur », « créditeur », « soldé », « nul », « maximum »,
  // « sans mouvement », « ouverture débitrice non apurée », « équilibre »,
  // « manuel »…
  function lireControle(texte) {
    var t = sansAccents(texte);
    if (/manuel|reviseur|hors outil/.test(t)) return 'manuel';
    if (/equilibre/.test(t)) return 'equilibre';
    if (/sans mouvement|non mouvemente/.test(t)) return 'sansMouvement';
    if (/ouverture|ancien|apure/.test(t)) {
      var debit = /debit/.test(t);
      var credit = /credit/.test(t);
      if (debit === credit) return null;
      return debit ? 'ouvertureDebit' : 'ouvertureCredit';
    }
    var deb = /debiteur|debit\b/.test(t);
    var cred = /crediteur|credit\b/.test(t);
    if (deb && cred) return null;
    if (/non nul|pas nul|different|non solde/.test(t)) return null;
    if (deb) return 'debiteur';
    if (cred) return 'crediteur';
    if (/max|seuil|plafond/.test(t)) return 'maximum';
    if (/\bnul\b|zero|\bsolde\b/.test(t)) return 'nul';
    return null;
  }

  // Liste de comptes d'une règle : débuts de numéros (« 401 », « 40* ») et
  // intervalles (« 60-65 », « 60 à 65 »), séparés par des espaces ou des
  // virgules. « Tous » vise tous les comptes. Renvoie null si un élément est
  // illisible.
  function lireComptes(texte) {
    if (/^(tous|toutes|tous les comptes|\*)$/.test(sansAccents(texte))) return [{ debut: '' }];
    var t = String(texte).toUpperCase().replace(/\s+(?:A|À|AU)\s+/g, '-').replace(/\s*-\s*/g, '-');
    var mots = t.split(/(?:\s+ET\s+|[\s,;|\/+])+/);
    var selecteurs = [];
    for (var i = 0; i < mots.length; i++) {
      var mot = mots[i].replace(/[*%]+$/, '');
      if (mot === '') continue;
      var intervalle = /^([0-9][0-9A-Z]*)-([0-9][0-9A-Z]*)$/.exec(mot);
      if (intervalle) {
        if (intervalle[1].length !== intervalle[2].length || intervalle[1] > intervalle[2]) return null;
        selecteurs.push({ de: intervalle[1], a: intervalle[2] });
      } else if (/^[0-9][0-9A-Z]*$/.test(mot)) {
        selecteurs.push({ debut: mot });
      } else {
        return null;
      }
    }
    return selecteurs;
  }

  function correspond(numero, selecteurs) {
    for (var i = 0; i < selecteurs.length; i++) {
      var s = selecteurs[i];
      if (s.debut !== undefined) {
        if (numero.indexOf(s.debut) === 0) return true;
      } else {
        var debut = numero.slice(0, s.de.length);
        if (debut.length === s.de.length && debut >= s.de && debut <= s.a) return true;
      }
    }
    return false;
  }

  // Lit le référentiel : un tableau dont la première ligne donne les titres
  // des colonnes. Deux colonnes sont obligatoires : « Comptes » et
  // « Contrôle ». Les lignes illisibles sont écartées et signalées : aucune
  // règle n'est devinée.
  function lireReferentiel(lignes) {
    var entete = -1;
    var roles = null;
    for (var i = 0; i < Math.min(lignes.length, 20); i++) {
      var essai = rolesDesColonnes(lignes[i]);
      if (essai.comptes !== undefined && essai.controle !== undefined) {
        entete = i;
        roles = essai;
        break;
      }
    }
    if (!roles) return { ok: false, erreur: 'colonnes', regles: [], avertissements: [], documents: [] };

    var lire = function (ligne, role) {
      return roles[role] === undefined ? '' : cellule(ligne, roles[role]);
    };
    var regles = [];
    var avertissements = [];
    var documents = [];
    for (i = entete + 1; i < lignes.length; i++) {
      var ligne = lignes[i];
      if (ligneVide(ligne)) continue;
      var numero = i + 1;
      var texteControle = lire(ligne, 'controle');
      var controle = lireControle(texteControle);
      var texteComptes = lire(ligne, 'comptes');
      var comptes = lireComptes(texteComptes);
      // Un contrôle à faire par le réviseur, ou sur l'ensemble de la balance,
      // peut ne viser aucun compte en particulier.
      var sansCompte = (controle === 'manuel' || controle === 'equilibre') && comptes && comptes.length === 0;
      if (!comptes || (comptes.length === 0 && !sansCompte)) {
        avertissements.push({ ligne: numero, motif: 'comptes', valeur: texteComptes });
        continue;
      }
      if (controle === 'equilibre') comptes = [{ debut: '' }];
      var texteSauf = lire(ligne, 'sauf');
      var sauf = lireComptes(texteSauf);
      if (!sauf) {
        avertissements.push({ ligne: numero, motif: 'sauf', valeur: texteSauf });
        continue;
      }
      if (!controle) {
        avertissements.push({ ligne: numero, motif: 'controle', valeur: texteControle });
        continue;
      }
      var seuil = null;
      if (controle === 'maximum') {
        var lu = lireMontant(lire(ligne, 'seuil'));
        if (!lu || lu.vide || lu.valeur < 0) {
          avertissements.push({ ligne: numero, motif: 'seuil', valeur: lire(ligne, 'seuil') });
          continue;
        }
        seuil = lu.valeur;
      }
      var source = lire(ligne, 'document');
      if (source !== '' && documents.indexOf(source) === -1) documents.push(source);
      regles.push({
        ref: lire(ligne, 'ref') || 'R' + (regles.length + 1),
        ligne: numero,
        comptes: comptes,
        texteComptes: texteComptes,
        sauf: sauf,
        texteSauf: texteSauf,
        controle: controle,
        seuil: seuil,
        libelle: lire(ligne, 'libelle'),
        note: lire(ligne, 'note'),
        document: source,
        emplacement: lire(ligne, 'emplacement')
      });
    }
    return { ok: true, regles: regles, avertissements: avertissements, documents: documents };
  }

  /* ------------------------------------------------------------------ */
  /* Application des règles                                             */
  /* ------------------------------------------------------------------ */

  // Constat factuel si le compte ne respecte pas la règle, sinon null.
  function controler(compte, regle) {
    var solde = compte.solde;
    var s = sens(solde);
    var constat = 'Solde ' + s + (s === 'nul' ? '' : ' de ' + montant(solde));
    var reste;
    switch (regle.controle) {
      case 'debiteur':
        return s === 'créditeur' ? constat + ' : la règle attend un solde débiteur.' : null;
      case 'crediteur':
        return s === 'débiteur' ? constat + ' : la règle attend un solde créditeur.' : null;
      case 'nul':
        return s !== 'nul' ? constat + ' : la règle attend un solde nul.' : null;
      case 'maximum':
        return Math.abs(solde) > regle.seuil + TOLERANCE
          ? constat + ' : supérieur au seuil de ' + montant(regle.seuil) + '.' : null;
      case 'sansMouvement':
        return Math.abs(compte.mvtDebit) <= TOLERANCE && Math.abs(compte.mvtCredit) <= TOLERANCE
          ? 'Aucun mouvement sur la période (' + constat.charAt(0).toLowerCase() + constat.slice(1) + ').' : null;
      case 'ouvertureDebit':
        // Les crédits de la période sont imputés d'abord au solde d'ouverture :
        // ce qui en reste est, au minimum, antérieur à la période.
        reste = arrondir(Math.min(compte.ouverture - compte.mvtCredit, solde));
        return compte.ouverture > TOLERANCE && reste > TOLERANCE
          ? 'Solde débiteur de ' + montant(compte.ouverture) + ' à l\'ouverture et ' +
            (compte.mvtCredit > TOLERANCE ? montant(compte.mvtCredit) + ' de crédits' : 'aucun crédit') +
            ' sur la période : il reste au moins ' + montant(reste) + ' de ce solde d\'ouverture non apuré.' : null;
      case 'ouvertureCredit':
        reste = arrondir(Math.min(-compte.ouverture - compte.mvtDebit, -solde));
        return compte.ouverture < -TOLERANCE && reste > TOLERANCE
          ? 'Solde créditeur de ' + montant(compte.ouverture) + ' à l\'ouverture et ' +
            (compte.mvtDebit > TOLERANCE ? montant(compte.mvtDebit) + ' de débits' : 'aucun débit') +
            ' sur la période : il reste au moins ' + montant(reste) + ' de ce solde d\'ouverture non apuré.' : null;
      default:
        return null;
    }
  }

  // Une règle est-elle applicable à cette balance ? (voir ETATS)
  function etatRegle(regle, balance) {
    if (regle.controle === 'manuel') return 'manuel';
    var besoin = BESOINS[regle.controle];
    if (besoin && besoin.ouverture && !balance.ouverture) return 'sans-ouverture';
    if (besoin && besoin.mouvements && !balance.mouvements) return 'sans-mouvements';
    if (regle.controle === 'equilibre') {
      // Une balance auxiliaire (les seuls comptes clients, par exemple) n'est
      // pas équilibrée par nature.
      var classes = {};
      var nb = 0;
      for (var i = 0; i < balance.comptes.length; i++) {
        var classe = balance.comptes[i].numero.charAt(0);
        if (!classes[classe]) {
          classes[classe] = true;
          nb++;
        }
      }
      if (nb < 2) return 'partielle';
    }
    return 'appliquee';
  }

  // Écarts entre le total des débits et celui des crédits : [{ constat, ecart }].
  function controlerEquilibre(balance) {
    var t = balance.totaux;
    var parties = [['Soldes de clôture', t.finDebit, t.finCredit, true],
      ['Mouvements de la période', t.mvtDebit, t.mvtCredit, balance.mouvements],
      ['Soldes d\'ouverture', t.debutDebit, t.debutCredit, balance.ouverture]];
    var constats = [];
    for (var p = 0; p < parties.length; p++) {
      var ecart = arrondir(parties[p][1] - parties[p][2]);
      if (!parties[p][3] || Math.abs(ecart) <= TOLERANCE) continue;
      constats.push({
        ecart: ecart,
        constat: parties[p][0] + ' : total des débits ' + montant(parties[p][1]) + ', total des crédits ' + montant(parties[p][2]) +
          ', soit un écart de ' + montant(ecart) + '.' +
          (balance.illisibles ? ' Comptes au montant illisible, non compris dans ces totaux : ' + balance.illisibles + '.' : '')
      });
    }
    return constats;
  }

  // Applique chaque règle du référentiel aux comptes qu'elle vise.
  function appliquer(balance, regles) {
    var sortie = {
      comptes: [],
      anomalies: [],
      parRegle: [],
      compteurs: {
        comptes: 0, avecAnomalie: 0, anomalies: 0, globales: 0, sansAnomalie: 0, horsRegles: 0, illisibles: 0,
        appliquees: 0, inapplicables: 0, manuelles: 0
      }
    };
    var n = sortie.compteurs;
    var r;
    for (r = 0; r < regles.length; r++) {
      var etat = etatRegle(regles[r], balance);
      sortie.parRegle.push({ comptes: 0, anomalies: 0, etat: etat });
      if (etat === 'appliquee') n.appliquees++;
      else if (etat === 'manuel') n.manuelles++;
      else n.inapplicables++;
    }
    // Contrôles sur l'ensemble de la balance.
    for (r = 0; r < regles.length; r++) {
      if (regles[r].controle !== 'equilibre' || sortie.parRegle[r].etat !== 'appliquee') continue;
      var ecarts = controlerEquilibre(balance);
      for (var e = 0; e < ecarts.length; e++) {
        sortie.parRegle[r].anomalies++;
        n.anomalies++;
        n.globales++;
        sortie.anomalies.push({
          compte: { ligne: null, numero: 'Balance', intitule: 'Ensemble de la balance', solde: ecarts[e].ecart, global: true },
          regle: regles[r],
          constat: ecarts[e].constat
        });
      }
    }
    for (var i = 0; i < balance.comptes.length; i++) {
      var c = balance.comptes[i];
      var revu = {
        ligne: c.ligne, numero: c.numero, intitule: c.intitule, solde: c.solde, ouverture: c.ouverture,
        mvtDebit: c.mvtDebit, mvtCredit: c.mvtCredit, regles: [], anomalies: 0, resultat: ''
      };
      n.comptes++;
      if (c.illisible) {
        revu.resultat = 'illisible';
        n.illisibles++;
        sortie.comptes.push(revu);
        continue;
      }
      for (r = 0; r < regles.length; r++) {
        var regle = regles[r];
        if (sortie.parRegle[r].etat !== 'appliquee' || regle.controle === 'equilibre') continue;
        if (!correspond(c.numero, regle.comptes) || correspond(c.numero, regle.sauf)) continue;
        revu.regles.push(regle.ref);
        sortie.parRegle[r].comptes++;
        var constat = controler(c, regle);
        if (constat) {
          revu.anomalies++;
          sortie.parRegle[r].anomalies++;
          sortie.anomalies.push({ compte: revu, regle: regle, constat: constat });
        }
      }
      if (revu.anomalies) {
        revu.resultat = 'anomalie';
        n.avecAnomalie++;
        n.anomalies += revu.anomalies;
      } else if (revu.regles.length) {
        revu.resultat = 'sans-anomalie';
        n.sansAnomalie++;
      } else {
        revu.resultat = 'hors-regles';
        n.horsRegles++;
      }
      sortie.comptes.push(revu);
    }
    return sortie;
  }

  /* ------------------------------------------------------------------ */
  /* Fichier Excel                                                      */
  /* ------------------------------------------------------------------ */

  var STYLE_TITRE_COLONNE = 1;
  var STYLE_MONTANT = 2;
  var STYLE_RENVOI = 3;
  var STYLE_GRAND_TITRE = 4;
  var STYLE_GRAS = 5;

  var STYLES = O.DEBUT_XML + '<styleSheet xmlns="' + O.NS_PRINCIPAL + '">' +
    '<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E2F3"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="6">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">' +
    '<alignment vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
    '</styleSheet>';

  // Une case : null (vide), un nombre, un texte, ou { v: valeur, s: style }.
  function xmlCase(ref, contenu, styleParDefaut) {
    var valeur = contenu;
    var style = styleParDefaut || 0;
    if (contenu !== null && typeof contenu === 'object') {
      valeur = contenu.v;
      style = contenu.s;
    }
    if (valeur === null || valeur === undefined || valeur === '') return '';
    var attributStyle = style ? ' s="' + style + '"' : '';
    if (typeof valeur === 'number') return '<c r="' + ref + '"' + attributStyle + '><v>' + String(valeur) + '</v></c>';
    return '<c r="' + ref + '" t="inlineStr"' + attributStyle + '><is><t xml:space="preserve">' +
      O.texteXml(O.couper(String(valeur), O.MAX_LONGUEUR_CELLULE)) + '</t></is></c>';
  }

  // Une feuille : { nom, largeurs, lignes, tableau }. « tableau » : la première
  // ligne donne les titres des colonnes (figée, avec filtres).
  function xmlFeuille(feuille, active) {
    var w = new O.Ecrivain();
    var nbLignes = feuille.lignes.length;
    var nbCol = feuille.largeurs.length;
    var zone = 'A1:' + O.lettre(nbCol - 1) + Math.max(1, nbLignes);
    w.ecrire(O.DEBUT_XML + '<worksheet xmlns="' + O.NS_PRINCIPAL + '" xmlns:r="' + O.NS_RELATIONS + '">');
    w.ecrire('<dimension ref="' + zone + '"/><sheetViews><sheetView' + (active ? ' tabSelected="1"' : '') + ' workbookViewId="0">');
    if (feuille.tableau) {
      w.ecrire('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>');
    }
    w.ecrire('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>');
    for (var j = 0; j < nbCol; j++) {
      w.ecrire('<col min="' + (j + 1) + '" max="' + (j + 1) + '" width="' + feuille.largeurs[j] + '" customWidth="1"/>');
    }
    w.ecrire('</cols><sheetData>');
    for (var i = 0; i < nbLignes; i++) {
      var ligne = feuille.lignes[i];
      var xml = '';
      for (j = 0; j < ligne.length; j++) {
        xml += xmlCase(O.lettre(j) + (i + 1), ligne[j], feuille.tableau && i === 0 ? STYLE_TITRE_COLONNE : 0);
      }
      if (xml) w.ecrire('<row r="' + (i + 1) + '">' + xml + '</row>');
    }
    w.ecrire('</sheetData>' + (feuille.tableau ? '<autoFilter ref="' + zone + '"/>' : '') +
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>');
    return w.fin();
  }

  function debiteur(solde) {
    return solde !== null && solde > TOLERANCE ? { v: solde, s: STYLE_MONTANT } : null;
  }

  function crediteur(solde) {
    return solde !== null && solde < -TOLERANCE ? { v: -solde, s: STYLE_MONTANT } : null;
  }

  function renvoi(texte) {
    return { v: texte, s: STYLE_RENVOI };
  }

  function gras(texte) {
    return { v: texte, s: STYLE_GRAS };
  }

  function somme(n) {
    return { v: n, s: STYLE_MONTANT };
  }

  // Partie du document d'où vient une règle : « document — référence ».
  function partie(regle) {
    var nom = regle.document || '(document non indiqué)';
    return regle.emplacement ? nom + ' — ' + regle.emplacement : nom;
  }

  function feuilleSynthese(resultat, regles, infos) {
    var n = resultat.compteurs;
    var t = infos.totaux;
    var lignes = [
      [{ v: 'Revue d\'analyse des comptes', s: STYLE_GRAND_TITRE }],
      [],
      [gras('Balance'), infos.balance || ''],
      [gras('Date de la revue'), infos.date || ''],
      [gras('Référentiel de règles'), infos.referentiel || ''],
      [],
      [gras('Comptes revus'), n.comptes - n.illisibles],
      [gras('Comptes avec au moins une anomalie signalée'), n.avecAnomalie],
      [gras('Anomalies signalées'), n.anomalies],
      [gras('dont anomalies portant sur l\'ensemble de la balance'), n.globales],
      [gras('Comptes sans anomalie signalée'), n.sansAnomalie],
      [gras('Comptes auxquels aucune règle ne s\'applique'), n.horsRegles],
      [gras('Comptes non revus (montant illisible)'), n.illisibles],
      [gras('Lignes de la balance ignorées (titres, totaux, lignes sans numéro de compte)'), infos.ignorees || 0],
      [],
      [gras('Règles du référentiel'), regles.length],
      [gras('dont règles appliquées à cette balance'), n.appliquees],
      [gras('dont règles non applicables à cette balance (voir la feuille « Règles »)'), n.inapplicables],
      [gras('dont contrôles à réaliser par le réviseur, hors outil (voir la feuille « Contrôles manuels »)'), n.manuelles]
    ];
    if (t) {
      // Totaux de contrôle : ils permettent de vérifier que la balance a été lue en entier.
      lignes.push([]);
      lignes.push([gras('Totaux lus dans la balance'), gras('Débit'), gras('Crédit'), gras('Écart')]);
      if (infos.ouverture) {
        lignes.push(['Soldes d\'ouverture', somme(t.debutDebit), somme(t.debutCredit), somme(arrondir(t.debutDebit - t.debutCredit))]);
      }
      if (infos.mouvements) {
        lignes.push(['Mouvements de la période', somme(t.mvtDebit), somme(t.mvtCredit), somme(arrondir(t.mvtDebit - t.mvtCredit))]);
      }
      lignes.push(['Soldes de clôture', somme(t.finDebit), somme(t.finCredit), somme(arrondir(t.finDebit - t.finCredit))]);
    }

    // Par partie du document : règles appliquées, anomalies, contrôles manuels.
    var parties = [];
    var parPartie = {};
    var documents = [];
    var parDocument = {};
    for (var r = 0; r < regles.length; r++) {
      var cle = partie(regles[r]);
      if (!parPartie[cle]) {
        parPartie[cle] = { appliquees: 0, anomalies: 0, manuelles: 0 };
        parties.push(cle);
      }
      var etat = resultat.parRegle[r].etat;
      if (etat === 'appliquee') parPartie[cle].appliquees++;
      else if (etat === 'manuel') parPartie[cle].manuelles++;
      parPartie[cle].anomalies += resultat.parRegle[r].anomalies;
      var nom = regles[r].document || '(document non indiqué)';
      if (parDocument[nom] === undefined) {
        parDocument[nom] = 0;
        documents.push(nom);
      }
      parDocument[nom]++;
    }
    lignes.push([]);
    lignes.push([gras('Par partie du document'), gras('Règles appliquées'), gras('Anomalies signalées'), gras('Contrôles à réaliser par le réviseur')]);
    for (var p = 0; p < parties.length; p++) {
      lignes.push([parties[p], parPartie[parties[p]].appliquees, parPartie[parties[p]].anomalies, parPartie[parties[p]].manuelles]);
    }
    lignes.push([]);
    lignes.push([gras('Documents sources des règles'), gras('Nombre de règles')]);
    for (var d = 0; d < documents.length; d++) lignes.push([documents[d], parDocument[documents[d]]]);
    lignes.push([]);
    lignes.push([renvoi('Les seuls contrôles appliqués sont ceux du référentiel (feuille « Règles ») : aucun contrôle, ratio ou ' +
      'élément n\'a été ajouté. Ce fichier signale, il ne corrige rien : chaque anomalie reste à analyser et à justifier.')]);
    if (n.manuelles) {
      lignes.push([renvoi('Les points du document que l\'outil ne peut pas contrôler à partir de la seule balance sont listés dans la ' +
        'feuille « Contrôles manuels » : ils restent à réaliser par le réviseur.')]);
    }
    return { nom: 'Synthèse', largeurs: [80, 24, 24, 24], lignes: lignes, tableau: false };
  }

  function feuilleAnomalies(resultat) {
    var lignes = [['N° de compte', 'Intitulé', 'Solde débiteur', 'Solde créditeur', 'Anomalie signalée', 'Règle', 'Contrôle',
      'Libellé de la règle', 'Document source', 'Référence dans le document', 'Niveau de risque (à compléter)',
      'Correction recommandée (à compléter)', 'Analyse / justification (à compléter)']];
    for (var i = 0; i < resultat.anomalies.length; i++) {
      var a = resultat.anomalies[i];
      lignes.push([a.compte.numero, a.compte.intitule, debiteur(a.compte.solde), crediteur(a.compte.solde), renvoi(a.constat),
        a.regle.ref, CONTROLES[a.regle.controle], renvoi(a.regle.libelle), renvoi(a.regle.document), renvoi(a.regle.emplacement),
        null, null, null]);
    }
    return { nom: 'Anomalies', largeurs: [16, 38, 16, 16, 55, 12, 26, 55, 32, 26, 20, 40, 45], lignes: lignes, tableau: true };
  }

  function mouvement(n) {
    return n !== null && n !== undefined && Math.abs(n) > TOLERANCE ? { v: n, s: STYLE_MONTANT } : null;
  }

  function feuilleComptes(resultat) {
    var lignes = [['N° de compte', 'Intitulé', 'Ouverture débit', 'Ouverture crédit', 'Mouvements débit', 'Mouvements crédit',
      'Solde débiteur', 'Solde créditeur', 'Règles appliquées', 'Anomalies', 'Résultat', 'Ligne dans la balance']];
    for (var i = 0; i < resultat.comptes.length; i++) {
      var c = resultat.comptes[i];
      var ouverture = c.ouverture === undefined ? null : c.ouverture;
      lignes.push([c.numero, c.intitule, debiteur(ouverture), crediteur(ouverture), mouvement(c.mvtDebit), mouvement(c.mvtCredit),
        debiteur(c.solde), crediteur(c.solde), c.regles.join(', '),
        c.resultat === 'illisible' ? null : c.anomalies, RESULTATS[c.resultat], c.ligne]);
    }
    return { nom: 'Comptes revus', largeurs: [16, 38, 16, 16, 16, 16, 16, 16, 28, 11, 30, 12], lignes: lignes, tableau: true };
  }

  // Les règles que l'outil applique (ou appliquerait si la balance avait les
  // colonnes nécessaires). Les contrôles manuels ont leur propre feuille.
  function feuilleRegles(resultat, regles) {
    var lignes = [['Règle', 'Comptes', 'Sauf', 'Contrôle', 'Seuil', 'Libellé de la règle', 'Précision', 'Document source',
      'Référence dans le document', 'État', 'Comptes concernés', 'Anomalies signalées']];
    for (var r = 0; r < regles.length; r++) {
      var regle = regles[r];
      var etat = resultat.parRegle[r].etat;
      if (etat === 'manuel') continue;
      var appliquee = etat === 'appliquee';
      lignes.push([regle.ref, regle.texteComptes, regle.texteSauf, CONTROLES[regle.controle],
        regle.seuil === null ? null : { v: regle.seuil, s: STYLE_MONTANT }, renvoi(regle.libelle), renvoi(regle.note || ''),
        renvoi(regle.document), renvoi(regle.emplacement), renvoi(ETATS[etat]),
        appliquee && regle.controle !== 'equilibre' ? resultat.parRegle[r].comptes : null,
        appliquee ? resultat.parRegle[r].anomalies : null]);
    }
    return { nom: 'Règles', largeurs: [12, 24, 16, 26, 14, 55, 45, 32, 26, 30, 12, 12], lignes: lignes, tableau: true };
  }

  // Les points du document que la balance seule ne permet pas de contrôler.
  function feuilleManuels(resultat, regles) {
    var lignes = [['Règle', 'Contrôle à réaliser (texte du document)', 'Pourquoi l\'outil ne le fait pas', 'Document source',
      'Référence dans le document', 'Conclusion du réviseur (à compléter)']];
    for (var r = 0; r < regles.length; r++) {
      if (resultat.parRegle[r].etat !== 'manuel') continue;
      lignes.push([regles[r].ref, renvoi(regles[r].libelle), renvoi(regles[r].note || ''), renvoi(regles[r].document),
        renvoi(regles[r].emplacement), null]);
    }
    return { nom: 'Contrôles manuels', largeurs: [12, 60, 60, 32, 26, 50], lignes: lignes, tableau: true };
  }

  // Fabrique le fichier .xlsx de la revue : feuilles « Synthèse »,
  // « Anomalies », « Comptes revus », « Règles » et, si le référentiel en
  // contient, « Contrôles manuels ». Renvoie une liste de morceaux d'octets
  // (pour un Blob).
  // infos : { balance, date, referentiel, ignorees, totaux, ouverture,
  // mouvements } (repris dans la synthèse).
  function genererXlsx(resultat, regles, infos) {
    if (!regles || !regles.length) throw new Error('aucune règle');
    if (!resultat.comptes.length) throw new Error('aucun compte');
    infos = infos || {};
    var feuilles = [feuilleSynthese(resultat, regles, infos), feuilleAnomalies(resultat),
      feuilleComptes(resultat), feuilleRegles(resultat, regles)];
    if (resultat.compteurs.manuelles) feuilles.push(feuilleManuels(resultat, regles));

    var types = O.DEBUT_XML + '<Types xmlns="' + O.NS_TYPES + '">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="' + O.TYPE_TABLEUR + 'sheet.main+xml"/>';
    var classeur = O.DEBUT_XML + '<workbook xmlns="' + O.NS_PRINCIPAL + '" xmlns:r="' + O.NS_RELATIONS + '">' +
      '<bookViews><workbookView activeTab="0"/></bookViews><sheets>';
    var noms = '';
    var liens = [];
    var texte = function (nom, contenuXml) { return { nom: nom, morceaux: [O.encoder(contenuXml)] }; };
    var parties = [];
    for (var f = 0; f < feuilles.length; f++) {
      var chemin = 'worksheets/sheet' + (f + 1) + '.xml';
      types += '<Override PartName="/xl/' + chemin + '" ContentType="' + O.TYPE_TABLEUR + 'worksheet+xml"/>';
      classeur += '<sheet name="' + O.attributXml(feuilles[f].nom) + '" sheetId="' + (f + 1) + '" r:id="rId' + (f + 1) + '"/>';
      if (feuilles[f].tableau) {
        // Zone des filtres, déclarée comme le fait Excel.
        noms += '<definedName name="_xlnm._FilterDatabase" localSheetId="' + f + '" hidden="1">\'' +
          O.texteXml(feuilles[f].nom) + '\'!$A$1:$' + O.lettre(feuilles[f].largeurs.length - 1) + '$' +
          feuilles[f].lignes.length + '</definedName>';
      }
      liens.push(['worksheet', chemin]);
      parties.push({ nom: 'xl/' + chemin, morceaux: xmlFeuille(feuilles[f], f === 0) });
    }
    types += '<Override PartName="/xl/styles.xml" ContentType="' + O.TYPE_TABLEUR + 'styles+xml"/></Types>';
    classeur += '</sheets><definedNames>' + noms + '</definedNames><calcPr calcId="191029"/></workbook>';
    liens.push(['styles', 'styles.xml']);

    return O.zipper([
      texte('[Content_Types].xml', types),
      texte('_rels/.rels', O.relations([['officeDocument', 'xl/workbook.xml']])),
      texte('xl/workbook.xml', classeur),
      texte('xl/_rels/workbook.xml.rels', O.relations(liens)),
      texte('xl/styles.xml', STYLES)
    ].concat(parties));
  }

  return {
    CONTROLES: CONTROLES,
    ETATS: ETATS,
    RESULTATS: RESULTATS,
    numeroCompte: numeroCompte,
    lireMontant: lireMontant,
    detecterColonnes: detecterColonnes,
    lireBalance: lireBalance,
    ressembleABalance: ressembleABalance,
    lireControle: lireControle,
    lireComptes: lireComptes,
    lireReferentiel: lireReferentiel,
    appliquer: appliquer,
    sens: sens,
    genererXlsx: genererXlsx
  };
}));
