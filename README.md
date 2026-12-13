# Présence

Application web de gestion des appels par QR code, conçue à partir du cahier des charges « Présence professeurs ».

## Fonctionnalités

- Comptes professeurs, connexion, déconnexion et réinitialisation de mot de passe par e-mail via Brevo.
- Classes, listes d’étudiants, ajout manuel ou import CSV/Excel.
- QR codes signés HMAC renouvelés toutes les 20 secondes ; la période courante et la précédente sont acceptées.
- Liaison d’un appareil avec matricule et code de vérification ; les codes et jetons sont stockés sous forme de hash.
- Présences à l’heure, en retard ou absentes, actualisées toutes les trois secondes.
- Clôture d’appel, corrections manuelles journalisées et déblocage d’appareil.
- Historique, statistiques par étudiant, export PDF et Excel.
- Contrôle facultatif par adresse IP publique du Wi-Fi de l’établissement.
- Interface en français, responsive, utilisable sur téléphone sans application native.

## Lancer en local

Python 3.11 ou plus récent est recommandé.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
$env:SECRET_KEY = (python -c "import secrets; print(secrets.token_hex(32))")
python app.py
```

Ouvrez ensuite <http://127.0.0.1:5000>. La base SQLite est créée dans `instance\presence.db`.

Pour un déploiement, définissez `SECRET_KEY` avec une valeur aléatoire persistante et `DATABASE_URL` avec une base PostgreSQL. Activez le proxy approuvé avec `TRUST_PROXY=1` uniquement si l’application est derrière un proxy inverse de confiance. En HTTPS, les cookies d’appareil sont automatiquement marqués `Secure`.

### Envoi des courriels

Les courriels transactionnels (approbation d’inscription et réinitialisation du mot de passe) passent par l’API HTTPS de Brevo. Cela fonctionne avec l’offre Render Free, qui bloque les connexions SMTP sortantes. Configurez `BREVO_API_KEY` avec une clé API Brevo et `EMAIL_FROM` avec une adresse d’expéditeur vérifiée dans Brevo.

### Approbation des inscriptions

Chaque nouvelle demande de compte reste bloquée jusqu’à la décision de l’administrateur. Configurez `REGISTRATION_APPROVAL_EMAIL` avec l’adresse qui reçoit les demandes et `PUBLIC_BASE_URL` avec l’URL HTTPS publique du site. L’e-mail contient un lien sécurisé, à usage unique et valable 24 heures, qui ouvre une page pour approuver ou refuser la demande. Les comptes déjà existants restent actifs.

### Contrôle Wi-Fi

Enregistrez l’IP publique du réseau de l’établissement depuis la page de classe, puis cochez « Exiger le Wi-Fi de l’école » au démarrage de l’appel. Si l’application est déployée derrière un proxy, configurez ce proxy et n’activez `TRUST_PROXY=1` que lorsque ses en-têtes sont contrôlés par l’infrastructure.

## Import des étudiants

Utilisez un fichier `.csv`, `.xlsx` ou `.xlsm` avec les en-têtes. Les fichiers CSV séparés par des virgules ou des points-virgules sont acceptés, ainsi que les encodages UTF-8 et Windows-1252 :

```text
matricule,nom,prénom,code de vérification
```

Chaque étudiant doit recevoir un code unique et difficile à deviner d’au moins 16 caractères par un canal privé. Le code est haché lors de l’import et ne peut pas être récupéré depuis l’application. Un enseignant peut remplacer un ancien code depuis le formulaire de modification de l’étudiant.

## Tests

```powershell
python -m unittest discover -s tests -v
```

Les tests exercent les règles de présence, l’expiration du QR, la liaison d’appareil, la clôture, les corrections, les exports et l’isolation des classes entre professeurs.

## Mise en ligne

### Déployer sur Render

Le fichier `render.yaml` configure le service web Render existant en Oregon et demande `DATABASE_URL` comme variable secrète. Pour rester sur une offre gratuite, une base Neon Free peut être utilisée : son offre gratuite est permanente, avec des quotas (1 Go de stockage et 100 heures de calcul par projet) et une mise en veille automatique après inactivité. Le service web gratuit Render s’endort également après 15 minutes sans trafic et son système de fichiers local n’est pas persistant.

1. Envoyez le projet sur GitHub.
2. Créez un projet PostgreSQL sur Neon avec l’offre Free et copiez sa chaîne de connexion PostgreSQL.
3. Dans les paramètres du service Render `Presence-Professeurs`, ajoutez `DATABASE_URL` avec cette chaîne comme valeur secrète, puis redéployez.

`SECRET_KEY` est générée par Render et `TRUST_PROXY` est activé pour son proxy HTTPS. Pour l’envoi de courriels, configurez `BREVO_API_KEY` et `EMAIL_FROM`. L’approbation des inscriptions nécessite également `REGISTRATION_APPROVAL_EMAIL` et `PUBLIC_BASE_URL`.

La nouvelle base sera vide : les données de `instance\presence.db` sur votre ordinateur et celles éventuellement stockées par le service Render ne sont pas copiées automatiquement. Neon Free met le calcul en veille après inactivité ; la première requête suivante peut être plus lente.
