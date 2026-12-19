# Suivi technique IMACAB

Application web de suivi quotidien pour les agents techniques : pannes (avec leur bon de travail), arrêts préventifs, défauts par machine (taux = défauts ÷ bobines, détail par bobine), suivi des NC (mineures ou majeures, comptées à part), réclamations, essais, écarts de tournée, tableau de bord et rapports PowerPoint (« Rapport d'agent technique ») hebdomadaires et mensuels.

- Chaque agent se connecte avec **son identifiant et son mot de passe** et voit **seulement ses machines**.
- L'**administrateur** voit toutes les machines, gère la base machines (Zone, Agent, Machine), les comptes, le planning préventif et les paramètres des rapports.
- Marche sur PC et téléphone (Chrome). Sans réseau, les saisies restent sur l'appareil et partent quand la connexion revient.

L'application est une page web statique (GitHub Pages). Les comptes et les données sont dans un projet **Firebase** gratuit (plan Spark, sans carte bancaire).

---

## 1. Mettre l'application en ligne (GitHub Pages)

1. Sur GitHub, ouvre le dépôt > **Settings** > **Pages**.
2. *Source* : **Deploy from a branch**. *Branch* : **main**, dossier **/ (root)**. **Save**.
3. Après 1 à 2 minutes, l'adresse s'affiche : `https://<ton-compte>.github.io/suivi-technique-imacab/`.

GitHub Pages gratuit demande un dépôt **public**. Le code ne contient ni noms d'agents ni données : elles sont dans Firebase, protégées par les règles de sécurité.

Tant que Firebase n'est pas configuré, l'application propose un **mode démo** (données dans le navigateur, sur l'appareil).

## 2. Créer le projet Firebase (une seule fois, environ 10 minutes)

1. Va sur <https://console.firebase.google.com> avec un compte Google, **Créer un projet** (ex. `suivi-technique-imacab`). Google Analytics : pas nécessaire.
2. **Authentication** > **Commencer** > onglet **Sign-in method** > **Adresse e-mail/Mot de passe** > Activer > Enregistrer.
3. **Firestore Database** > **Créer une base de données** > mode **production** > emplacement en Europe (ex. `eur3` ou `europe-west1`).
4. Dans Firestore, onglet **Règles** : efface tout, colle le contenu du fichier [`firestore.rules`](firestore.rules) de ce dépôt, puis **Publier**.
5. Roue dentée > **Paramètres du projet** > en bas **Vos applications** > icône **Web `</>`** > nom `suivi-technique` > **Enregistrer l'application**. Firebase affiche un bloc `firebaseConfig` : copie les valeurs dans [`js/config.js`](js/config.js) (ou envoie-les pour qu'elles soient mises dans le dépôt). Ces valeurs ne sont pas secrètes : la sécurité vient des règles de l'étape 4.

## 3. Première connexion

1. Ouvre l'adresse de l'application. L'écran **Première installation** demande ton nom (comme dans la base, ex. `A.NOM`), un identifiant et un mot de passe : c'est le compte **administrateur**.
2. **Paramètres** > **Base machines** : copie le tableau depuis Excel (colonnes Zone, Agent technique, Machine), colle-le, **Enregistrer la base machines**. Les lignes sans agent (N/A) sont ignorées.
3. **Paramètres** > **Comptes des agents** : pour chaque agent, son nom (comme dans la base), un identifiant (ex. `a.nom`) et un mot de passe. Ses machines viennent de la base. Donne-lui son identifiant et son mot de passe ; il peut le changer dans **Mon compte**.
4. **Paramètres de la zone** : entête des rapports, logo, intervenants maintenance, planning des arrêts préventifs.

L'administrateur choisit en haut ce qu'il regarde : ses machines, toutes les machines, un agent ou une zone. Le rapport PowerPoint suit ce choix.

## 4. Reprendre les anciennes saisies

Dans l'ancienne version, **Paramètres** > **Télécharger une sauvegarde (.json)**. Dans cette application, **Paramètres** > **Importer une sauvegarde**. Les anciens noms `MONOSIL1`, `DRUM TWISTER 1` et `DRUM TWISTER 2` deviennent `MONOSIL`, `DR TWISTER` et `DR TWISTER 2`. Les photos ne sont pas dans la sauvegarde.

## 4 bis. Importer les fichiers Excel du système

**Paramètres** > **Importer les fichiers du système** : choisir un ou plusieurs fichiers `.xlsx` sortis du système.
- « Intervention - intervenant » : une panne par **Numéro** (les lignes d'un même numéro, une par intervenant, sont regroupées). Date de création = Date Demande ; Type Int. (CURATIF, AMELIOR, ADAP_TR_NF, PREV_PLAN, PREV_N_PLA, CONSO, COURBE) ; PANNE = description ; TRAVAUX = action ; intervenants = Nom Agent Maint. ; Date réception remplie = bon soldé à cette date ; ANNULE = annulé.
- « Indicateur défauts par machine » : un jour de défauts par ligne (Total, Nbr Bobine, types de défauts en lignes de détail à compléter).
- Chaque saisie va sur sa machine, donc chez l'agent de cette machine ; les machines hors base (ou hors du compte d'un agent) sont ignorées.
- Ce qui est déjà dans l'application est gardé et mis à jour, jamais doublé : un bon avec le même N° sur la même machine (saisi à la main ou importé), ou le même jour de défauts d'une machine, est la même saisie. Ce qui a été ajouté dans l'application reste. Les doublons trouvés sont fusionnés dans la saisie la plus ancienne et supprimés.
- Les intervenants maintenance (Nom Agent Maint.) des machines importées sont ajoutés à la liste des intervenants (liste de la zone pour l'administrateur, liste de l'agent pour un agent).
- Le fichier est lu dans le navigateur par un petit lecteur qui ne prend que les valeurs (aucune formule ni macro). Il n'est envoyé nulle part.

## 5. Mot de passe oublié

Firebase ne permet pas à l'application de lire ou de changer le mot de passe d'un autre compte. Dans la console Firebase > **Authentication** > **Users**, supprime l'utilisateur (si la création de comptes est fermée, rajoute-le aussitôt avec **Add user** et un nouveau mot de passe), puis recrée le compte dans l'application avec le même identifiant et ce mot de passe. Ses saisies restent (elles sont rangées par machine).

Pour bloquer un agent : **Comptes des agents** > **Modifier** > décoche **Compte actif**.

## 6. Données, limites et coût

- Données : projet Firebase (Google Cloud), emplacement choisi à l'étape 2.3. Vérifie avec le service informatique d'IMACAB que ces données peuvent y être stockées.
- Plan gratuit Spark : 1 Go de base, 50 000 lectures et 20 000 écritures par jour. Les saisies sont rangées par machine et par mois (une lecture par machine et par mois), donc une équipe de quelques agents reste loin des limites. Les photos des bons sont réduites (environ 100 à 300 Ko) et rangées dans la base.
- Sauvegarde : **Paramètres** > **Télécharger une sauvegarde (.json)** de temps en temps.

## 6 bis. Sécurité

Ce que fait l'application :
- **Règles Firestore** (`firestore.rules`) : un agent lit et écrit seulement les machines de son compte et ses propres réglages ; seul l'administrateur gère la base, les paramètres et les comptes. Un compte désactivé ne lit plus rien. Les saisies et les photos sont contrôlées (forme du document, taille).
- **Saisies contrôlées à l'affichage** : tout ce qui vient de la base est lu comme du texte (dates, heures, type et photo vérifiés). Une saisie mal formée ou piégée est ignorée et ne peut pas exécuter de code dans la page de l'administrateur.
- **Politique de sécurité de la page** (Content-Security-Policy dans `index.html`) : seuls les scripts du site s'exécutent ; pas de script extérieur, pas de cadre. La page refuse de s'afficher dans le cadre d'un autre site.
- **Mots de passe** : 8 caractères minimum, avec des lettres et des chiffres, sans l'identifiant ni le nom. Firebase bloque les essais répétés.
- **« Rester connecté sur cet appareil »** : à décocher sur un PC partagé, la session se ferme avec le navigateur.

À faire une fois dans la console Firebase (conseillé) :
1. Publier les règles de `firestore.rules` à chaque fois qu'elles changent (**Firestore Database** > **Règles** > **Publier**).
2. **Authentication** > **Settings** > **User actions** : décocher **Enable create (sign-up)** et **Enable deletion**, puis **Save**. Personne ne peut alors créer de compte depuis l'extérieur. Pour un nouvel agent : **Authentication** > **Users** > **Add user** (e-mail `identifiant@suivi-imacab.example.com` et son mot de passe), puis **Créer le compte** dans l'application avec le même identifiant et le même mot de passe.
3. Protéger le compte Google (propriétaire du projet Firebase) et le compte GitHub (qui publie le site) par la **validation en deux étapes**.

## 6 ter. Rapport PowerPoint

Ordre du rapport : couverture, synthèse (cartes et tableau par machine, évolution du mois, Pareto des pannes, taux de défauts = total des défauts ÷ total des bobines, par agent technique avec son objectif, planning préventif), puis une partie par machine (résumé, évolution, Pareto des pannes, courbe du taux de défauts et Pareto des défauts ou des NC, bons, défauts par jour et détail, NC, réclamations, essais et écarts, plan d'actions de la machine).

**Paramètres** > **Objectif du taux de défauts par agent technique (%)** (et un objectif de la zone pour le total et pour un agent sans objectif) : au-dessus, le taux s'affiche en rouge et les courbes montrent la ligne de l'objectif.

## 7. Application Android (APK)

Lien à envoyer aux agents : https://mezanass1997-commits.github.io/suivi-technique-imacab/apk/suivi-technique-imacab.apk (aussi dans Paramètres, « Application Android »).

1. Ouvrir le lien sur le téléphone Android et télécharger le fichier.
2. Ouvrir le fichier. Si le téléphone le demande, autoriser l'installation d'applications pour Chrome ou le gestionnaire de fichiers.
3. Ouvrir « Suivi technique » et se connecter avec son identifiant.

L'APK ouvre l'application en ligne : chaque mise à jour du site arrive sur les téléphones toute seule, sans réinstaller. Elle s'ouvre aussi sans réseau (après une première ouverture avec internet) ; les saisies partent quand le réseau revient. Les rapports PowerPoint et Excel sont enregistrés dans Téléchargements/Suivi technique.

Sur iPhone (pas d'APK) : ouvrir https://mezanass1997-commits.github.io/suivi-technique-imacab/ dans Safari, bouton Partager, « Sur l'écran d'accueil », puis Ajouter. Même compte, mêmes données, mises à jour automatiques.

Un nouvel APK n'est nécessaire que si le dossier `android/` change. Dans ce cas : augmenter `versionCode` et `versionName` dans `android/app/build.gradle`, construire (`gradle assembleRelease` dans `android/`, avec le SDK Android), copier l'APK dans `apk/suivi-technique-imacab.apk` et mettre le même numéro dans `apk/version.json`. Les téléphones qui ont l'ancienne version voient alors un bandeau « Nouvelle version ». La clé de signature (`android/keystore.properties` et le fichier `.jks`) n'est jamais mise dans le dépôt : sans la même clé, il faut désinstaller l'ancienne application avant d'installer la nouvelle (les données restent dans Firebase).

## Organisation du code

| Fichier | Rôle |
|---|---|
| `index.html` | page, styles, écrans |
| `js/head.js` | lancé en premier : refuse l'affichage dans le cadre d'un autre site, étiquettes des tableaux sur téléphone |
| `js/config.js` | configuration Firebase du projet |
| `js/core.js` | types de saisies, dates, statistiques, PowerPoint et Excel (sans page web, testable avec Node) |
| `js/app.js` | écrans, connexion, comptes, base machines, synchronisation Firebase |
| `firestore.rules` | règles de sécurité Firestore (qui voit quelle machine) |
| `vendor/` | bibliothèques : Firebase (Apache-2.0), PptxGenJS (MIT), SheetJS (Apache-2.0) |
| `tools/` | reconstruire `vendor/firebase.js` : `cd tools && npm install && npm run build:firebase` |
| `sw.js` | ouverture sans réseau (copie locale des fichiers de l'application, réseau d'abord) |
| `android/` | application Android (WebView qui ouvre le site, photo, enregistrement des rapports) |
| `apk/` | APK à télécharger et `version.json` (dernière version de l'APK) |

Données Firestore :

- `config/setup` : propriétaire de l'installation ; `config/settings` : paramètres de la zone ; `config/base` : base machines.
- `users/<uid>` : nom, identifiant, rôle (`admin` ou `agent`), actif, machines.
- `machines/<machine>/months/<AAAA-MM>` : `{ r: { <id>: saisie } }`.
- `photos/<id>` : photo d'une panne, d'une NC, d'une réclamation ou d'un écart (image JPEG en texte), avec la machine.
- `prefs/<uid>` : réglages personnels de l'agent, qu'il est seul à écrire : `intervenants` (sa liste d'intervenants maintenance) et `plan` (son planning des arrêts préventifs, pour ses machines). Sans liste ou sans planning, ceux de la zone (« par défaut », réglés par l'administrateur) sont utilisés.

Les identifiants sont transformés en adresse `identifiant@suivi-imacab.example.com` pour Firebase (domaine réservé, aucun e-mail n'est envoyé).
