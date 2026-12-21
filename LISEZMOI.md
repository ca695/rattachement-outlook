# Module Outlook « Rattacher au dossier »

Cabinet Charly AVISSEAU — enregistre un courriel et ses pièces jointes dans le dossier OneDrive de l'affaire, depuis Outlook classique.

## Ce que fait le module

Un bouton **Rattacher au dossier** apparaît dans le ruban d'Outlook quand un courriel est ouvert (reçu ou envoyé). Il ouvre un volet à droite :

1. **Dossier** : suggestion automatique (mots de l'intitulé dans l'objet ou le message, expéditeur déjà rattaché), ou recherche par quelques lettres. La liste vient de OneDrive > DOSSIERS CABINET.
2. **Éléments** : le courriel (fichier .eml) et chaque pièce jointe, cochés par défaut. Les images de signature sont ignorées. Chaque élément a son sous-dossier, proposé d'après son nom (conclusions, jugement… → 2-Procédures ; facture → 5-Financier ; mail e-Barreau → 6-RPVA ; sinon 1-Correspondances). On peut le changer.
3. **Rattacher** : les fichiers sont déposés dans le sous-dossier, nommés « AAAA-MM-JJ - nom ». Le sous-dossier est créé s'il manque, et un fichier de même nom n'est jamais écrasé. Le courriel reçoit la catégorie Outlook « Dossier : nom du dossier ».
4. **Mémoire** : le module retient le dossier choisi pour chaque correspondant, et le propose la fois suivante.

Dans le logiciel de gestion, l'onglet **Documents** du dossier affiche aussitôt ces fichiers.

## Mise en place (une seule fois)

### 1. Hébergement (gratuit, GitHub Pages)
1. Créer un compte sur github.com, puis un dépôt public nommé `rattachement-outlook`.
2. Y déposer **tous les fichiers de ce dossier** (Add file > Upload files), dossier `assets` compris.
3. Settings > Pages > Source : « Deploy from a branch », branche `main`, dossier `/ (root)` > Save.
4. L'adresse du module est alors : `https://VOTRE-COMPTE.github.io/rattachement-outlook`

Ces fichiers ne contiennent aucune donnée du cabinet : ce sont les pages du volet. Les courriels et documents restent dans votre compte Microsoft.

### 2. Déclaration de l'application (Microsoft Entra ID — Secib ou vous-même avec le rôle « Administrateur d'applications »)
- Nouvelle inscription : « Rattachement dossiers – Cabinet AVISSEAU », comptes de cette organisation uniquement.
- Plateforme **Application monopage (SPA)**, avec trois adresses de redirection :
  - `brk-multihub://VOTRE-COMPTE.github.io`
  - `https://VOTRE-COMPTE.github.io/rattachement-outlook/taskpane.html`
  - `https://VOTRE-COMPTE.github.io/rattachement-outlook/auth.html`
- Autorisations d'API > Microsoft Graph > Déléguées : **User.Read** et **Files.ReadWrite**, puis « Accorder un consentement d'administrateur ».
- Noter l'**ID d'application (client)** et l'**ID de l'annuaire (locataire)**.

### 3. Configuration
- `config.js` : remplacer `A-COMPLETER-ID-APPLICATION` et `A-COMPLETER-ID-LOCATAIRE` par les deux identifiants.
- `manifest.xml` : remplacer partout `https://A-COMPLETER-HEBERGEMENT` par l'adresse du module (étape 1), sans « / » final.
- Redéposer ces deux fichiers sur GitHub.

(Vous pouvez aussi transmettre l'adresse et les deux identifiants à Claude, qui renverra les fichiers complétés.)

### 4. Installation dans Outlook classique
Accueil > **Obtenir des compléments** (ou Fichier > Gérer les compléments) > **Mes compléments** > **Ajouter un complément personnalisé** > **À partir d'un fichier…** > choisir `manifest.xml`.
Si l'option est absente, Secib doit autoriser les compléments personnalisés (rôle « My Custom Apps »), ou déployer `manifest.xml` via le Centre d'administration Microsoft 365 > Paramètres > Applications intégrées.

À la première utilisation, une fenêtre Microsoft peut demander de se connecter avec ca@avisseau-avocat.com.

## Contenu
- `manifest.xml` — déclaration du complément pour Outlook
- `taskpane.html`, `taskpane.js`, `taskpane.css` — le volet
- `auth.html` — fenêtre de connexion de secours
- `commands.html`, `aide.html`, `assets/` — fichiers requis par Outlook
- `config.js` — identifiants et réglages
