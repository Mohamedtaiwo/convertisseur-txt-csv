# Convertisseur TXT vers CSV

Un petit outil web, gratuit et simple, pour transformer un fichier texte (`.txt`) en fichier `.csv` qui s'ouvre directement dans Excel.

**Utiliser l'outil : [convertisseur-txt-csv.vercel.app](https://convertisseur-txt-csv.vercel.app)**

> **Votre fichier reste sur votre ordinateur. Rien n'est envoyé ni conservé.**

## À quoi sert cet outil ?

Beaucoup de logiciels et de sites (banque, mutuelle, carnet d'adresses, inventaire…) permettent d'exporter des données dans un fichier texte (`.txt`). Ouvert tel quel dans Excel, ce fichier s'affiche souvent mal : tout est entassé dans une seule colonne, ou les accents sont remplacés par des signes bizarres (`Ã©` au lieu de `é`).

La page propose **trois outils**, au choix dès l'accueil :

- **TXT en CSV** : transforme le fichier en `.csv` qu'Excel ouvre proprement, avec une colonne par information et des accents corrects ;
- **TXT en tableau croisé dynamique** : transforme le fichier en classeur Excel (`.xlsx`) contenant un vrai tableau croisé dynamique (voir [plus bas](#tableau-croisé-dynamique)) ;
- **Revue des comptes** : passe en revue les comptes d'une balance (classeur Excel, `.csv` ou `.txt`) avec les règles de revue, et fait ressortir les anomalies dans un classeur Excel (voir [plus bas](#revue-des-comptes)).

## Comment l'utiliser

1. Ouvrez [la page de l'outil](https://convertisseur-txt-csv.vercel.app) dans votre navigateur (Edge, Chrome, Firefox ou Safari, sur ordinateur, tablette ou téléphone).
2. Choisissez l'outil **TXT en CSV**. (Le lien **Changer d'outil** permet de revenir à l'accueil.)
3. Cliquez sur **Choisir mon fichier .txt** et choisissez votre fichier. Vous pouvez aussi le faire glisser sur la page.
4. **Vérifiez le tableau** : les 10 premières lignes s'affichent, rangées en colonnes A, B, C… comme dans Excel.
5. Cliquez sur **Télécharger le fichier CSV**. Le fichier garde le nom de l'original : `releve.txt` devient `releve.csv`.
6. Pour l'ouvrir dans Excel, cliquez dessus dans la liste des téléchargements du navigateur, ou double-cliquez dessus dans le dossier *Téléchargements*. Sur téléphone ou tablette, il se trouve dans l'application *Fichiers*.

Si vous transformez plusieurs fois le même fichier, le navigateur numérote les nouveaux : `releve (1).csv`, `releve (2).csv`… Prenez le plus récent.

Pour convertir un autre fichier, cliquez sur **Recommencer**.

### Si le tableau est mal découpé

L'outil devine tout seul comment les colonnes sont séparées dans votre fichier. S'il se trompe (tout est dans une seule colonne, ou des informations sont coupées au mauvais endroit), choisissez le bon séparateur dans la liste sous le tableau : tabulations, points-virgules, virgules, barres verticales, plusieurs espaces, ou rien (une seule colonne). Le tableau se met à jour aussitôt.

### Quel format choisir ?

| Choix | Séparateur | Encodage | Pour qui ? |
|---|---|---|---|
| **Excel (recommandé)** | point-virgule `;` | UTF-8 avec BOM | Excel en français : un double-clic suffit ; les accents s'affichent bien et les codes (codes postaux, téléphones) gardent leurs zéros. |
| **CSV standard** | virgule `,` | UTF-8 sans BOM | Les autres logiciels (format CSV standard, RFC 4180). Ne convient pas à Excel en français. |

## Tableau croisé dynamique

Le second outil de la page crée un fichier Excel (`.xlsx`) contenant vos données et un **vrai tableau croisé dynamique**, que vous pourrez encore modifier dans Excel (déplacer les champs, changer les calculs, ajouter des segments…).

1. Sur l'accueil, choisissez l'outil **TXT en tableau croisé dynamique**, puis votre fichier `.txt`.
2. Vérifiez le tableau de vos données. Juste en dessous, l'outil fait une **proposition automatique** : par exemple la somme des montants par catégorie, avec les mois en colonnes. Les lignes de titre au-dessus du tableau et les lignes de total sont ignorées, pour ne rien compter deux fois.
3. Modifiez les choix si besoin, l'aperçu se met à jour aussitôt :
   - **Lignes** (avec un second niveau possible) et **Colonnes** ;
   - **Valeurs calculées** : jusqu'à trois, avec somme, nombre, moyenne, minimum ou maximum ;
   - **Afficher les valeurs** telles quelles, ou en % du total général, de la ligne ou de la colonne ;
   - **Trier les lignes** par ordre alphabétique ou selon la valeur ;
   - **Filtre** : choisissez une colonne et cochez les valeurs à garder.
4. Les **dates sont regroupées automatiquement** : choisissez « Date (mois) », « Date (trimestre) » ou « Date (année) ».
5. Cliquez sur **Télécharger le tableau croisé (Excel)**. Le fichier `releve.txt` devient `releve - tableau croisé.xlsx`.

Dans Excel, le tableau croisé est sur la première feuille, vos données sur la feuille « Données ». Excel calcule le tableau croisé à l'ouverture : si un bandeau « Mode protégé » s'affiche (fichier venant d'Internet), cliquez sur **Activer la modification** pour qu'il se remplisse.

## Revue des comptes

Le troisième outil passe en revue les comptes d'une **balance** (balance générale ou auxiliaire, arrêtée en cours d'exercice ou à la clôture) et fait ressortir les anomalies éventuelles dans un fichier Excel.

**Les seuls contrôles appliqués sont ceux du référentiel de règles**, tiré des documents qui font foi : aucun contrôle, ratio ou élément n'est ajouté. L'outil signale, il ne corrige rien : chaque anomalie reste à analyser et à justifier.

1. Sur l'accueil, choisissez l'outil **Revue des comptes**, puis votre balance : un classeur Excel `.xlsx`, ou un fichier `.csv` ou `.txt`. (Un classeur à l'ancien format `.xls`, ou protégé par un mot de passe, s'enregistre d'abord en `.xlsx` depuis Excel.)
2. Vérifiez le tableau. Les colonnes de la balance sont reconnues toutes seules : numéro de compte, intitulé, soldes de clôture (débit et crédit, ou une seule colonne) et, si la balance les donne, **soldes d'ouverture** et **mouvements**. Corrigez-les dans les listes si besoin. Les lignes de titre et de total sont ignorées. D'un classeur à plusieurs feuilles, une seule est lue : la première feuille visible qui ressemble à une balance (une page de garde est donc sautée), ou, à défaut, la première qui contient des données. Son nom est affiché.
3. Les règles intégrées au site sont appliquées aussitôt. Pour utiliser les vôtres, cliquez sur **Utiliser mon propre fichier de règles** : elles restent chargées pour les balances suivantes, jusqu'à ce que vous changiez d'outil ou quittiez la page.
4. Cliquez sur **Télécharger la revue (Excel)**. Le fichier `balance.xlsx` devient `balance - revue des comptes.xlsx`.

Le classeur de revue contient cinq feuilles :

| Feuille | Contenu |
|---|---|
| **Synthèse** | La balance et le référentiel utilisés, la date, le nombre de comptes revus et d'anomalies, les totaux lus dans la balance (pour vérifier qu'elle a été lue en entier), le décompte par partie du document. |
| **Anomalies** | Une ligne par anomalie : compte, solde, anomalie signalée, règle concernée, document source et référence dans ce document, et trois colonnes à compléter : niveau de risque, correction recommandée, analyse / justification. |
| **Comptes revus** | Tous les comptes de la balance (ouverture, mouvements, solde), les règles appliquées à chacun et le résultat : anomalie signalée, aucune anomalie signalée, ou aucune règle applicable. |
| **Règles** | Les règles appliquées, avec la façon dont chacune est mise en œuvre, le nombre de comptes concernés et d'anomalies. Une règle qui demande des colonnes absentes de la balance y est marquée « non applicable ». |
| **Contrôles manuels** | Les points des documents que la balance seule ne permet pas de contrôler (jugement, seuil non fixé, pièces absentes) : ils restent à réaliser par le réviseur, avec une colonne « Conclusion » à compléter. |

### Le référentiel intégré

Le fichier `js/regles-revue.js` transcrit, contrôle par contrôle, le document « Prompt pour la revue des comptes - essai » (dix familles de contrôles, référentiel comptable OHADA). Chaque ligne cite le texte du document et la partie où il se trouve.

- Un contrôle que la balance permet de faire est traduit en mécanisme : sens du solde selon la nature du compte, solde nul, compte sans mouvement, solde d'ouverture non apuré, équilibre de la balance. La colonne « Précision » dit comment.
- Un contrôle qui demande un jugement, un seuil que le document ne fixe pas, ou des pièces absentes de la balance est marqué « Manuel » : l'outil ne le fait pas et le liste dans la feuille « Contrôles manuels ». Il ne propose ni niveau de risque, ni écriture de correction.
- Les numéros de comptes viennent du plan comptable SYSCOHADA, auquel le document renvoie. **Cette correspondance est à faire valider par le comptable avant toute utilisation réelle.**

« Créances anciennes » et « dettes anciennes » : une balance ne donne pas l'âge des soldes. L'outil signale la part du solde d'ouverture que les règlements de la période n'ont pas couverte ; elle est, au minimum, antérieure à la période. Une créance ancienne masquée par des règlements récents n'est donc pas signalée.

### Le fichier de règles

C'est un tableau enregistré en `.xlsx`, `.csv` ou `.txt`, avec une ligne par règle. Sa première ligne donne les titres des colonnes (dans n'importe quel ordre) :

| Colonne | Contenu |
|---|---|
| **Comptes** (obligatoire) | Le début des numéros de compte visés : `401`, `47, 58`, un intervalle `60 à 62`, ou `Tous`. |
| **Contrôle** (obligatoire) | `Solde débiteur`, `Solde créditeur`, `Solde nul`, `Maximum`, `Sans mouvement`, `Ouverture débitrice non apurée`, `Ouverture créditrice non apurée`, `Équilibre` (de la balance), ou `Manuel` (contrôle laissé au réviseur : listé, jamais appliqué). |
| **Seuil** | Le montant à ne pas dépasser, pour le contrôle `Maximum`. |
| **Sauf** | Les comptes à ne pas contrôler parmi ceux visés : `409`. |
| **Règle** | Le numéro ou le code de la règle. |
| **Libellé** | Le texte de la règle, tel qu'il figure dans le document. |
| **Précision** | Comment la règle est appliquée, ou pourquoi elle est laissée au réviseur. |
| **Document** | Le nom du document d'où vient la règle. |
| **Référence** | L'endroit où la trouver dans ce document : page, article, paragraphe. |

Une ligne illisible (comptes ou contrôle non reconnus) est écartée et signalée dans la page : rien n'est deviné. Un écart d'un demi-centime n'est pas une anomalie. Le contrôle `Équilibre` n'est pas appliqué à une balance auxiliaire (une seule classe de comptes), qui n'est pas équilibrée par nature.

Le fichier de règles, comme la balance, reste sur votre ordinateur. Le fichier `js/regles-revue.js`, lui, est public : n'y mettez que des règles dont la publication est autorisée.

Pour essayer l'outil :

- `exemples/balance-ohada-fictive.xlsx` : une balance inventée au plan SYSCOHADA, avec quelques anomalies glissées exprès (banque et caisse créditrices, client créditeur, fournisseur débiteur, créance et dette anciennes…), à passer en revue avec le référentiel intégré ;
- `exemples/balance-fictive.txt` et `exemples/regles-fictives.txt` : une balance et un fichier de règles au plan comptable français. **Ces règles d'exemple sont inventées pour la démonstration : elles ne viennent d'aucun document et ne doivent pas servir à une vraie revue.**

## Confidentialité

L'outil est conçu pour que vos données ne quittent pas votre appareil.

- **Tout se passe dans votre navigateur.** Aucun serveur ne reçoit ni ne traite vos fichiers : le site n'est fait que de fichiers fixes (HTML, CSS et JavaScript). Votre fichier est lu, converti et téléchargé sur place.
- **Rien n'est envoyé.** Le code de la page ne contient aucune fonction d'envoi, et des tests automatiques le vérifient. En plus, une règle de sécurité (*Content-Security-Policy*) interdit à la page de charger quoi que ce soit depuis un autre site ou de lui envoyer des données (requêtes, formulaires, images, polices, scripts).
- **Rien n'est conservé.** Ni cookies, ni stockage dans le navigateur (localStorage, sessionStorage, IndexedDB, cache). Après le téléchargement, les données sont effacées de la page, et l'adresse temporaire du fichier généré est libérée peu après (au plus 40 secondes, le temps que le navigateur l'enregistre ; aussitôt si vous cliquez sur **Recommencer** ou quittez la page). Le bouton **Recommencer** remet tout à zéro, et quitter la page efface tout. Seule trace, comme pour tout téléchargement : le navigateur garde le nom du fichier CSV dans sa liste des téléchargements.
- **Aucun mouchard.** Pas de statistiques de visite, pas de publicité, pas de polices ni de scripts venant d'autres sites.
- **Vous pouvez le vérifier.** Une fois la page ouverte, coupez Internet : l'outil fonctionne toujours. Le code est court et public.

À savoir :

- La page elle-même est hébergée par Vercel. Comme tout hébergeur, Vercel peut enregistrer la visite de la page (adresse IP, date et heure). Le contenu de vos fichiers, lui, ne lui est jamais transmis.
- Les extensions installées dans le navigateur et ses services en ligne (comme la traduction automatique des pages) échappent aux règles de la page. Le tableau d'aperçu est marqué pour ne pas être traduit.

## Ce que l'outil sait faire

- **Encodage** détecté automatiquement : UTF-8 (avec ou sans BOM), sinon Windows-1252 (l'ancien encodage de Windows), pour que les accents restent corrects. Les fichiers UTF-16 (« Texte Unicode » d'Excel) sont aussi reconnus, ainsi que la plupart des fichiers qui mélangent UTF-8 et Windows-1252 (deux fichiers mis bout à bout, par exemple), avec un avertissement. Un fichier enregistré par un ancien logiciel (DOS, ancien Mac), dont les accents ne peuvent pas être reconnus, est en général signalé.
- **Séparateurs** : tabulation, point-virgule, virgule, barre verticale `|`, plusieurs espaces (colonnes alignées, y compris avec des cases vides, ou alignées avec la touche Tab dans le Bloc-notes). Détection automatique, modifiable à la main. Une virgule décimale (`12,40`) n'est pas prise pour un séparateur.
- **Guillemets**, selon les règles CSV standard (RFC 4180) : une valeur entre guillemets peut contenir des séparateurs, des retours à la ligne et des guillemets doublés (`""`). Un guillemet mal placé est gardé tel quel, sans rien perdre.
- **Lignes vides** : ignorées ; leur nombre est indiqué dans « Détails techniques ».
- **Fichier vide, dossier, document Word ou PDF, image, son ou vidéo** : refusés, avec un message simple. Les marques de fin des anciens fichiers DOS (Ctrl+Z) sont retirées ; un fichier qui se termine par des octets nuls (fin abîmée) est accepté, avec un avertissement. Un fichier coupé au milieu de son dernier caractère est en général signalé, mais pas toujours (par exemple s'il ne contient aucun autre accent).
- **Taille** : jusqu'à 50 Mo (un gros fichier peut demander quelques secondes).

## Bon à savoir avec Excel

En ouvrant un fichier CSV, Excel interprète lui-même certaines valeurs. Il supprime les zéros du début (`06000` devient `6000`), arrondit les longs numéros, et prend pour une formule un texte qui commence par `=`, `+`, `-` ou `@` (une liste `- Pain`, `- Lait` afficherait `#NOM?`).

Pour l'éviter, le format **Excel** écrit ces valeurs-là sous la forme `="06000"`, qu'Excel affiche exactement comme dans le fichier d'origine :

- codes postaux et numéros qui commencent par 0 (`06000`, `0612345678`) ;
- numéros de 11 chiffres ou plus (SIRET, références) et numéros internationaux (`+33612345678`) ;
- textes qui commencent par `=`, `+`, `-` ou `@`.

Dans une colonne de codes de même longueur (codes postaux, téléphones…), tous les nombres entiers sont écrits de la même façon, pour que la colonne reste homogène (tri, alignement) : `75001` comme `06000`. Ces valeurs sont du texte : Excel ne les compte pas dans les sommes. Un code isolé, comme un numéro de compte en haut du relevé, ne change pas une colonne de montants ou de quantités : seul ce code est protégé. Un texte sur plusieurs lignes, ou très long, qui commence par `=`, `+`, `-` ou `@` est simplement précédé d'une espace.

Les nombres ordinaires (`-12,40`, `1 250,00 €`) et les dates restent des nombres et des dates, pour que les calculs fonctionnent ; Excel les affiche à sa façon (`12,40` devient `12,4`). Il transforme encore en date quelques valeurs courtes comme `3-4` ou `1/2`, et en nombre des références comme `2E45`.

La forme `="06000"` est prévue pour ouvrir le fichier dans Excel par un double-clic (ou par **Fichier › Ouvrir**). L'import d'Excel **Données › À partir d'un fichier texte/CSV**, LibreOffice ou certains aperçus l'affichent telle quelle. Pour ces usages, ou pour garder telles quelles des valeurs comme `3-4`, téléchargez le fichier au format **CSV standard**, qui écrit toutes les valeurs telles quelles, puis, dans Excel, utilisez **Données › À partir d'un fichier texte/CSV** et choisissez le type **Texte** pour la colonne concernée.

Si vous modifiez le tableau dans Excel, enregistrez-le avec **Fichier › Enregistrer sous**, au format **Classeur Excel (.xlsx)** : enregistré en CSV par Excel, il perdrait ses zéros du début et ses listes à tirets à la prochaine ouverture.

Avec le format **CSV standard** ouvert dans un tableur, une valeur qui commence par `=` ou `@`, ou par `+` ou `-` suivi de texte, peut être prise pour une formule (un calcul, un lien, ou l'erreur `#NOM?`). Si le fichier contient des textes écrits par d'autres personnes (libellés de virement, par exemple), ne cliquez pas sur un lien inattendu dans une cellule.

## Pour les curieux et les développeurs

| Fichier | Rôle |
|---|---|
| `index.html`, `style.css` | La page. |
| `js/conversion.js` | Toute la logique de conversion, en fonctions pures (aucun accès au réseau ni à la page). |
| `js/tcd.js` | Le tableau croisé dynamique : préparation des données (nombres, dates), proposition automatique, calcul de l'aperçu, et fabrication du fichier `.xlsx` (sans aucune bibliothèque). Les adresses `schemas.openxmlformats.org` qu'il contient sont des noms de format exigés par Excel, jamais chargés. |
| `js/classeur.js` | La lecture d'un classeur Excel `.xlsx` (archive ZIP, décompression, XML), sans aucune bibliothèque. Chaque fichier décompressé est vérifié par sa somme de contrôle : une erreur de lecture donne un refus, jamais un montant faux. |
| `js/revue.js` | La revue des comptes : reconnaissance des colonnes de la balance, lecture du fichier de règles, application des règles, et fabrication du classeur de revue. Aucune règle n'y est écrite, seulement des mécanismes. |
| `js/regles-revue.js` | Le référentiel de règles intégré au site : la transcription du document de revue, à faire valider par le comptable. |
| `js/app.js` | L'interface : choix du fichier, aperçu, téléchargement, effacement des données. |
| `exemples/` | Des fichiers de démonstration (`.txt` et un classeur `.xlsx`), aux données fictives. |
| `tests/` | Les tests automatiques. |
| `vercel.json` | Les règles de sécurité envoyées par l'hébergeur (Vercel) : les mêmes que dans la page, plus l'interdiction d'afficher l'outil à l'intérieur d'un autre site. |

Fichiers d'exemple :

- `contacts-utf8.txt` : UTF-8, points-virgules, valeurs entre guillemets contenant un point-virgule, des guillemets et un retour à la ligne ;
- `inventaire-windows1252.txt` : Windows-1252 avec fins de ligne Windows, tabulations, une ligne vide ;
- `budget-espaces-alignes.txt` : UTF-8 avec BOM, colonnes alignées par des espaces ;
- `balance-fictive.txt` et `regles-fictives.txt` : une balance et un fichier de règles inventés, pour essayer la revue des comptes.
- `balance-ohada-fictive.xlsx` : une balance inventée au plan SYSCOHADA, dans un classeur Excel, avec soldes d'ouverture, mouvements et soldes de clôture.

Aucune dépendance, aucune étape de construction. Les tests utilisent le module `node:test` intégré à Node.js (version 18.6 ou plus récente) :

```sh
node --test
```

Pour utiliser l'outil sans Internet, téléchargez le dépôt (bouton **Code › Download ZIP**), décompressez-le et ouvrez `index.html` dans votre navigateur.

## Licence

[MIT](LICENSE)
