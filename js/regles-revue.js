/*
 * regles-revue.js — Référentiel de règles intégré à l'outil « Revue des comptes »
 *
 * Ces règles sont la transcription, contrôle par contrôle, du document
 * « Prompt pour la revue des comptes - essai » (10 familles de contrôles,
 * référentiel comptable OHADA). Chaque ligne cite le texte du document
 * (colonne « Libellé ») et la partie où il se trouve (colonne « Référence »).
 *
 * AUCUNE règle n'est ajoutée de notre initiative :
 *   - un contrôle que la balance permet de faire est traduit en mécanisme
 *     (sens du solde, solde nul, compte sans mouvement, solde d'ouverture non
 *     apuré, équilibre). La colonne « Précision » dit comment ;
 *   - un contrôle qui demande un jugement, un seuil que le document ne fixe
 *     pas, ou des pièces absentes de la balance est marqué « Manuel » : l'outil
 *     ne le fait pas et le liste dans la feuille « Contrôles manuels ».
 *
 * Les numéros de comptes viennent du plan comptable SYSCOHADA, auquel le
 * document renvoie (« selon la nature du compte », « spécificités du
 * référentiel comptable OHADA »). CETTE CORRESPONDANCE EST À FAIRE VALIDER
 * PAR LE COMPTABLE avant toute utilisation réelle.
 *
 * Attention : ce fichier est publié avec le site. N'y mettre que des règles
 * dont la publication est autorisée ; sinon, garder le fichier de règles sur
 * son ordinateur et le charger dans l'outil (il n'est alors jamais envoyé).
 *
 * Format : le même tableau que le fichier de règles (voir le README), une
 * ligne par règle, la première ligne donnant les titres des colonnes.
 */
(function (racine) {
  'use strict';

  var DOC = 'Prompt pour la revue des comptes - essai';
  var P1 = '1. Contrôles généraux';
  var P2 = '2. Revue du cycle Trésorerie';
  var P3 = '3. Revue du cycle Clients';
  var P4 = '4. Revue du cycle Fournisseurs';
  var P5 = '5. Fiscalité';
  var P6 = '6. Charges et produits';
  var P7 = '7. Immobilisations';
  var P8 = '8. Comptes de personnel et organismes sociaux';
  var P9 = '9. Capitaux propres';
  var P10 = '10. Contrôle de cohérence du résultat';
  var PR = 'Restitution attendue';

  // Textes du document, repris tels quels.
  var T13 = 'Détecter les soldes anormaux (débiteurs ou créditeurs selon la nature du compte).';
  var T15 = 'Détecter les comptes sans mouvement ou présentant un risque de mauvaise affectation.';
  var T22 = 'Signaler les soldes créditeurs de banque ou les soldes débiteurs de caisse.';
  var T23 = 'Identifier les comptes d\'attente ou virements internes non soldés.';
  var T32 = 'Identifier les créances anciennes ou anormalement élevées.';
  var T51 = 'Vérifier la cohérence des comptes de TVA collectée, TVA déductible et TVA à décaisser.';
  var T52 = 'Contrôler les comptes d\'impôts et taxes.';
  var T54 = 'Signaler toute anomalie dans les comptes d\'impôts sur les bénéfices.';
  var T71 = 'Vérifier la cohérence des comptes d\'immobilisations et amortissements.';
  var T81 = 'Vérifier la cohérence des comptes de salaires, charges sociales et organismes sociaux.';
  var T91 = 'Vérifier le report à nouveau.';
  var T92 = 'Contrôler la cohérence du résultat de l\'exercice.';

  var NATURE = 'Nature du compte selon le plan SYSCOHADA : ';
  var DEBITEUR = 'Solde débiteur';
  var CREDITEUR = 'Solde créditeur';
  var NUL = 'Solde nul';
  var MANUEL = 'Manuel';

  // Une règle : [n°, comptes, sauf, contrôle, libellé (texte du document), précision, partie du document].
  var regles = [
    // 1. Contrôles généraux
    ['1.1', 'Tous', '', 'Équilibre', 'Vérifier l\'équilibre de la balance.',
      'Total des débits comparé au total des crédits, pour les soldes d\'ouverture, les mouvements et les soldes de clôture. ' +
      'Non appliqué à une balance auxiliaire (une seule classe de comptes).', P1],
    ['1.2', '', '', MANUEL, 'Identifier les variations inhabituelles des comptes.',
      'Le document ne fixe aucun critère chiffré de variation inhabituelle.', P1],
    ['1.3-a', '10', '104, 109', CREDITEUR, T13, NATURE + 'capital (10), hors compte de l\'exploitant (104) et capital souscrit non appelé (109).', P1],
    ['1.3-b', '109', '', DEBITEUR, T13, NATURE + 'apporteurs, capital souscrit non appelé (109).', P1],
    ['1.3-c', '11', '', CREDITEUR, T13, NATURE + 'réserves (11).', P1],
    ['1.3-d', '14 à 17, 19', '', CREDITEUR, T13, NATURE + 'subventions d\'investissement (14), provisions réglementées (15), emprunts et dettes ' +
      'assimilées (16), dettes de crédit-bail et contrats assimilés (17), provisions pour risques et charges (19).', P1],
    ['1.3-e', '31 à 38', '', DEBITEUR, T13, NATURE + 'stocks (31 à 38).', P1],
    ['1.3-f', '39', '', CREDITEUR, T13, NATURE + 'dépréciations des stocks (39).', P1],
    ['1.3-g', '409', '', DEBITEUR, T13, NATURE + 'fournisseurs débiteurs : avances et acomptes versés, emballages à rendre, rabais à obtenir (409).', P1],
    ['1.3-h', '419', '', CREDITEUR, T13, NATURE + 'clients créditeurs : avances et acomptes reçus, rabais à accorder (419).', P1],
    ['1.3-i', '4711', '', DEBITEUR, T13, NATURE + 'débiteurs divers (4711).', P1],
    ['1.3-j', '4712', '', CREDITEUR, T13, NATURE + 'créditeurs divers (4712).', P1],
    ['1.3-k', '476', '', DEBITEUR, T13, NATURE + 'charges constatées d\'avance (476).', P1],
    ['1.3-l', '477', '', CREDITEUR, T13, NATURE + 'produits constatés d\'avance (477).', P1],
    ['1.3-m', '49', '', CREDITEUR, T13, NATURE + 'dépréciations et provisions pour risques à court terme sur les tiers (49).', P1],
    ['1.3-n', '50, 51, 53', '', DEBITEUR, T13, NATURE + 'titres de placement (50), valeurs à encaisser (51), établissements financiers et assimilés (53).', P1],
    ['1.3-o', '56', '', CREDITEUR, T13, NATURE + 'banques, crédits de trésorerie et d\'escompte (56).', P1],
    ['1.3-p', '57', '', DEBITEUR, T13, NATURE + 'caisse (57). Une caisse ne peut pas être créditrice.', P1],
    ['1.3-q', '59', '', CREDITEUR, T13, NATURE + 'dépréciations et provisions pour risques à court terme sur la trésorerie (59).', P1],
    ['1.3-r', '60 à 69', '603, 6019, 6029, 6049, 6059, 6089, 619, 629, 639', DEBITEUR, T13,
      NATURE + 'charges des activités ordinaires (60 à 69), hors variations de stocks (603) et rabais, remises et ristournes obtenus.', P1],
    ['1.3-s', '70 à 79', '73', CREDITEUR, T13, NATURE + 'produits des activités ordinaires (70 à 79), hors variations de stocks de biens et de services produits (73).', P1],
    ['1.3-t', '81, 83, 85, 87', '', DEBITEUR, T13, NATURE + 'charges hors activités ordinaires : valeurs comptables des cessions (81), charges HAO (83), ' +
      'dotations HAO (85), participation des travailleurs (87).', P1],
    ['1.3-u', '82, 84, 86, 88', '', CREDITEUR, T13, NATURE + 'produits hors activités ordinaires : produits des cessions (82), produits HAO (84), ' +
      'reprises HAO (86), subventions d\'équilibre (88).', P1],
    ['1.4', '', '', MANUEL, 'Identifier les comptes présentant des mouvements significatifs nécessitant une justification.',
      'Le document ne fixe aucun seuil de mouvement significatif.', P1],
    ['1.5-a', 'Tous', '', 'Sans mouvement', T15,
      'Compte dont les mouvements au débit et au crédit sont nuls sur la période. Demande les colonnes de mouvements de la balance.', P1],
    ['1.5-b', '', '', MANUEL, T15, 'Risque de mauvaise affectation : demande l\'analyse des écritures (grand livre), absentes de la balance.', P1],

    // 2. Revue du cycle Trésorerie
    ['2.1', '', '', MANUEL, 'Vérifier les soldes de banque et de caisse.',
      'Demande les relevés bancaires, les états de rapprochement et le procès-verbal de caisse, absents de la balance. ' +
      'Le sens des soldes est contrôlé par les règles 2.2-a et 1.3-p.', P2],
    ['2.2-a', '52', '', DEBITEUR, T22, 'Banques (52) : un solde créditeur est signalé.', P2],
    ['2.2-b', '', '', MANUEL, T22,
      '« Soldes débiteurs de caisse » : appliqué à la lettre, ce contrôle signalerait toute caisse qui contient des espèces. ' +
      'Formulation à confirmer (probablement « soldes créditeurs de caisse », que la règle 1.3-p signale déjà).', P2],
    ['2.3-a', '585, 588', '', NUL, T23, 'Virements de fonds (585) et autres virements internes (588) : un solde non nul est signalé.', P2],
    ['2.3-b', '', '', MANUEL, T23,
      'Comptes d\'attente : indiquer les numéros des comptes d\'attente utilisés par l\'entité pour que l\'outil contrôle qu\'ils sont soldés.', P2],

    // 3. Revue du cycle Clients
    ['3.1', '', '', MANUEL, 'Analyser les comptes clients.',
      'Analyse d\'ensemble, qui relève du réviseur. L\'outil signale les soldes créditeurs (3.3) et les soldes d\'ouverture non apurés (3.2-a).', P3],
    ['3.2-a', '41', '419', 'Ouverture débitrice non apurée', T32,
      'Créances anciennes : la balance ne donne pas l\'âge des créances. L\'outil signale la part du solde débiteur d\'ouverture que les ' +
      'crédits de la période n\'ont pas couverte : elle est, au minimum, antérieure à la période. Demande les colonnes de soldes ' +
      'd\'ouverture et de mouvements.', P3],
    ['3.2-b', '', '', MANUEL, T32, 'Créances anormalement élevées : le document ne fixe aucun seuil.', P3],
    ['3.3', '41', '419', DEBITEUR, 'Détecter les soldes créditeurs de clients.', 'Clients et comptes rattachés (41), hors clients créditeurs (419).', P3],
    ['3.4', '', '', MANUEL, 'Vérifier la cohérence entre chiffre d\'affaires et comptes clients.',
      'Rapprochement à apprécier par le réviseur : le document ne donne aucun critère chiffré.', P3],
    ['3.5', '', '', MANUEL, 'Identifier les besoins éventuels de dépréciation.',
      'Demande l\'analyse du risque de non-recouvrement, créance par créance.', P3],

    // 4. Revue du cycle Fournisseurs
    ['4.1', '40', '409', CREDITEUR, 'Identifier les soldes débiteurs fournisseurs.', 'Fournisseurs et comptes rattachés (40), hors fournisseurs débiteurs (409).', P4],
    ['4.2', '40', '409', 'Ouverture créditrice non apurée', 'Détecter les dettes anciennes non apurées.',
      'La balance ne donne pas l\'âge des dettes. L\'outil signale la part du solde créditeur d\'ouverture que les débits de la période ' +
      'n\'ont pas couverte : elle est, au minimum, antérieure à la période. Demande les colonnes de soldes d\'ouverture et de mouvements.', P4],
    ['4.3', '', '', MANUEL, 'Vérifier la cohérence entre les achats comptabilisés et les dettes fournisseurs.',
      'Rapprochement à apprécier par le réviseur : le document ne donne aucun critère chiffré.', P4],

    // 5. Fiscalité
    ['5.1-a', '443', '', CREDITEUR, T51, 'État, TVA facturée (443) : TVA collectée, normalement créditrice.', P5],
    ['5.1-b', '445', '', DEBITEUR, T51, 'État, TVA récupérable (445) : TVA déductible, normalement débitrice.', P5],
    ['5.1-c', '4441', '', CREDITEUR, T51, 'État, TVA due (4441) : TVA à décaisser, normalement créditrice.', P5],
    ['5.1-d', '4449', '', DEBITEUR, T51, 'État, crédit de TVA à reporter (4449) : normalement débiteur.', P5],
    ['5.1-e', '', '', MANUEL, T51,
      'Le rapprochement entre TVA collectée, TVA déductible, TVA à décaisser et déclarations demande des pièces absentes de la balance. ' +
      'L\'outil contrôle seulement le sens des soldes (5.1-a à 5.1-d).', P5],
    ['5.2-a', '442, 446, 447', '', CREDITEUR, T52,
      'État, autres impôts et taxes (442), autres taxes sur le chiffre d\'affaires (446), impôts retenus à la source (447) : dettes envers l\'État.', P5],
    ['5.2-b', '4486', '', CREDITEUR, T52, 'État, charges à payer (4486).', P5],
    ['5.2-c', '4492', '', DEBITEUR, T52, 'État, avances et acomptes versés sur impôts (4492).', P5],
    ['5.2-d', '', '', MANUEL, T52, 'Le contrôle des bases et des déclarations demande des pièces absentes de la balance.', P5],
    ['5.3', '', '', MANUEL, 'Identifier les risques fiscaux ou les déclarations potentiellement incorrectes.',
      'Relève du jugement du réviseur et des déclarations fiscales, absentes de la balance.', P5],
    ['5.4-a', '441', '', CREDITEUR, T54, 'État, impôt sur les bénéfices (441) : dette envers l\'État.', P5],
    ['5.4-b', '89', '899', DEBITEUR, T54, 'Impôts sur le résultat (89) : charge, hors dégrèvements et annulations d\'impôts (899).', P5],

    // 6. Charges et produits
    ['6.1', '', '', MANUEL, 'Analyser les postes de charges et produits significatifs.', 'Le document ne fixe aucun seuil de signification.', P6],
    ['6.2', '', '', MANUEL, 'Identifier les écritures inhabituelles ou les reclassements potentiellement nécessaires.',
      'Demande le détail des écritures (grand livre, journaux), absent de la balance.', P6],
    ['6.3', '', '', MANUEL, 'Vérifier le respect du principe de séparation des exercices.',
      'Demande les pièces et les dates des opérations, absentes de la balance.', P6],
    ['6.4', '', '', MANUEL, 'Détecter les charges ou produits susceptibles de devoir être constatés d\'avance ou provisionnés.',
      'Demande les pièces et les dates des opérations, absentes de la balance.', P6],

    // 7. Immobilisations
    ['7.1-a', '20 à 27', '', DEBITEUR, T71, 'Immobilisations, valeurs brutes (20 à 27) : normalement débitrices.', P7],
    ['7.1-b', '28', '', CREDITEUR, T71, 'Amortissements (28) : normalement créditeurs.', P7],
    ['7.1-c', '29', '', CREDITEUR, T71, 'Dépréciations des immobilisations (29) : normalement créditrices.', P7],
    ['7.2', '', '', MANUEL, 'Identifier les immobilisations non amorties ou les amortissements incohérents.',
      'Demande le fichier des immobilisations et le rapprochement, nature par nature, des valeurs brutes et des amortissements. ' +
      'L\'outil contrôle seulement le sens des soldes (7.1-a à 7.1-c).', P7],
    ['7.3', '', '', MANUEL, 'Détecter les acquisitions susceptibles d\'avoir été enregistrées en charges.',
      'Demande le détail des comptes de charges (grand livre), absent de la balance.', P7],

    // 8. Comptes de personnel et organismes sociaux
    ['8.1-a', '42', '421, 4287', CREDITEUR, T81, 'Personnel (42) : dettes envers le personnel, hors avances et acomptes (421) et produits à recevoir (4287).', P8],
    ['8.1-b', '421', '', DEBITEUR, T81, 'Personnel, avances et acomptes (421) : normalement débiteur.', P8],
    ['8.1-c', '43', '4387', CREDITEUR, T81, 'Organismes sociaux (43) : dettes sociales, hors produits à recevoir (4387).', P8],
    ['8.1-d', '', '', MANUEL, T81,
      'Le rapprochement entre salaires, charges sociales et déclarations demande des pièces absentes de la balance. ' +
      'L\'outil contrôle seulement le sens des soldes (8.1-a à 8.1-c).', P8],
    ['8.2', '', '', MANUEL, 'Identifier les écarts entre les charges constatées et les dettes sociales.',
      'Rapprochement à apprécier par le réviseur : le document ne donne aucun critère chiffré.', P8],

    // 9. Capitaux propres
    ['9.1-a', '121', '', CREDITEUR, T91, 'Report à nouveau créditeur (121).', P9],
    ['9.1-b', '129', '', DEBITEUR, T91, 'Report à nouveau débiteur (129).', P9],
    ['9.2-a', '131', '', CREDITEUR, T92, 'Résultat net : bénéfice (131).', P9],
    ['9.2-b', '139', '', DEBITEUR, T92, 'Résultat net : perte (139).', P9],
    ['9.2-c', '', '', MANUEL, T92, 'Le rapprochement du résultat avec les produits et les charges de la période reste à faire par le réviseur.', P9],
    ['9.3', '130', '', NUL, 'Vérifier le traitement comptable de l\'affectation des résultats antérieurs.',
      'Résultat en instance d\'affectation (130) : s\'il n\'est pas soldé, le résultat antérieur n\'a pas encore été affecté à la date de la balance.', P9],

    // 10. Contrôle de cohérence du résultat
    ['10.1', '', '', MANUEL, 'Identifier les éléments susceptibles de surévaluer ou sous-évaluer le résultat.', 'Relève du jugement du réviseur.', P10],
    ['10.2', '', '', MANUEL, 'Quantifier autant que possible l\'impact des anomalies détectées.',
      'Le montant de chaque anomalie signalée figure dans la feuille « Anomalies » ; son impact sur le résultat reste à chiffrer par le réviseur.', P10],
    ['10.3', '', '', MANUEL, 'Évaluer le niveau de fiabilité du résultat comptable (Faible / Moyen / Élevé).', 'Relève du jugement du réviseur.', P10],

    // Restitution attendue
    ['R-A', '', '', MANUEL, 'Résumé exécutif : niveau de fiabilité de la comptabilité, principaux risques identifiés, principales corrections recommandées.',
      'Appréciation d\'ensemble, qui relève du réviseur. La feuille « Synthèse » donne les décomptes.', PR],
    ['R-C', '', '', MANUEL, 'Écritures de correction proposées : numéro de compte à débiter, numéro de compte à créditer, montant, justification comptable.',
      'L\'outil signale, il ne corrige rien : aucune écriture n\'est proposée.', PR],
    ['R-D', '', '', MANUEL, 'Conclusion : avis sur la fiabilité des états financiers, points à vérifier avant l\'établissement du bilan et de la liasse fiscale.',
      'Relève du réviseur.', PR]
  ];

  var lignes = [['Règle', 'Comptes', 'Sauf', 'Contrôle', 'Seuil', 'Libellé', 'Précision', 'Document', 'Référence']];
  for (var i = 0; i < regles.length; i++) {
    var r = regles[i];
    lignes.push([r[0], r[1], r[2], r[3], '', r[4], r[5], DOC, r[6]]);
  }

  var referentiel = {
    nom: DOC + ' (plan SYSCOHADA)',
    lignes: lignes
  };
  if (typeof module === 'object' && module !== null && module.exports) {
    module.exports = referentiel;
  } else {
    racine.ReglesRevue = referentiel;
  }
}(typeof globalThis !== 'undefined' ? globalThis : this));
