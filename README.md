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
$env:STUDENT_CODE_PEPPER = (python -c "import secrets; print(secrets.token_hex(32))")
python app.py
```

Gardez les mêmes valeurs secrètes lors des redémarrages si vous conservez les données. Ouvrez ensuite <http://127.0.0.1:5000>. La base SQLite est créée dans `instance\presence.db`.

Pour un déploiement, définissez `SECRET_KEY` avec une valeur aléatoire persistante et `DATABASE_URL` avec une base PostgreSQL. Activez le proxy approuvé avec `TRUST_PROXY=1` uniquement si l’application est derrière un proxy inverse de confiance. En HTTPS, les cookies d’appareil sont automatiquement marqués `Secure`.

### Envoi des courriels

La réinitialisation du mot de passe utilise l’API HTTPS de Brevo. Cela fonctionne avec l’offre Render Free, qui bloque les connexions SMTP sortantes. Configurez `BREVO_API_KEY` avec une clé API Brevo et `EMAIL_FROM` avec une adresse d’expéditeur vérifiée dans Brevo.

### Accès par invitation

Les nouveaux comptes nécessitent le code partagé défini dans `REGISTRATION_INVITE_CODE`. Configurez dans Render une valeur aléatoire d’au moins 24 caractères et communiquez-la uniquement aux enseignants autorisés. Toute personne ayant le code peut s’inscrire ; changez-le dans Render s’il est divulgué. Les comptes déjà existants restent actifs. L’inscription est bloquée si la variable n’est pas configurée.

### Contrôle Wi-Fi

Enregistrez l’IP publique du réseau de l’établissement depuis la page de classe, puis cochez « Exiger le Wi-Fi de l’école » au démarrage de l’appel. Si l’application est déployée derrière un proxy, configurez ce proxy et n’activez `TRUST_PROXY=1` que lorsque ses en-têtes sont contrôlés par l’infrastructure.

## Import des étudiants

Utilisez un fichier `.csv`, `.xlsx` ou `.xlsm` avec les en-têtes. Les fichiers CSV séparés par des virgules ou des points-virgules sont acceptés, ainsi que les encodages UTF-8 et Windows-1252 :

```text
matricule,nom,prénom,code de vérification
```

Chaque nouvel étudiant reçoit un code de vérification de 6 chiffres, à transmettre par un canal privé. Le code est haché lors de l’enregistrement et les essais d’association sont limités. Les anciens codes longs restent acceptés pour les étudiants déjà enregistrés ; un enseignant peut les remplacer par un code à 6 chiffres depuis le formulaire de modification.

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

`SECRET_KEY` et `STUDENT_CODE_PEPPER` sont générées par Render ; `TRUST_PROXY` est activé pour son proxy HTTPS. Pour un service Render déjà créé, ajoutez `STUDENT_CODE_PEPPER` dans Environment avec une valeur générée, puis enregistrez avant le déploiement. Configurez `REGISTRATION_INVITE_CODE` pour autoriser les nouvelles inscriptions. Pour activer la réinitialisation de mot de passe par courriel, configurez `BREVO_API_KEY` et `EMAIL_FROM`.

La nouvelle base sera vide : les données de `instance\presence.db` sur votre ordinateur et celles éventuellement stockées par le service Render ne sont pas copiées automatiquement. Neon Free met le calcul en veille après inactivité ; la première requête suivante peut être plus lente.
