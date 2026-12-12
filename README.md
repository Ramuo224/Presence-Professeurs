# Présence

Application web de gestion des appels par QR code, conçue à partir du cahier des charges « Présence professeurs ».

## Fonctionnalités

- Comptes professeurs, connexion, déconnexion et réinitialisation de mot de passe par e-mail (SMTP configurable).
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

### Réinitialisation par courriel

Le formulaire de réinitialisation nécessite une configuration SMTP. Définissez `SMTP_HOST`, `SMTP_PORT`, `SMTP_FROM`, `SMTP_USER` et `SMTP_PASSWORD`. Sans serveur SMTP configuré, la demande n’envoie pas de courriel.

### Contrôle Wi-Fi

Enregistrez l’IP publique du réseau de l’établissement depuis la page de classe, puis cochez « Exiger le Wi-Fi de l’école » au démarrage de l’appel. Si l’application est déployée derrière un proxy, configurez ce proxy et n’activez `TRUST_PROXY=1` que lorsque ses en-têtes sont contrôlés par l’infrastructure.

## Import des étudiants

Utilisez un fichier `.csv`, `.xlsx` ou `.xlsm` avec les en-têtes. Les fichiers CSV séparés par des virgules ou des points-virgules sont acceptés, ainsi que les encodages UTF-8 et Windows-1252 :

```text
matricule,nom,prénom,code de vérification
```

Chaque étudiant doit recevoir son code de vérification par un canal privé. Le code est haché lors de l’import et ne peut pas être récupéré depuis l’application.

## Tests

```powershell
python -m unittest discover -s tests -v
```

Les tests exercent les règles de présence, l’expiration du QR, la liaison d’appareil, la clôture, les corrections, les exports et l’isolation des classes entre professeurs.

## Mise en ligne

### Déployer sur Render

Le fichier `render.yaml` configure le service web et sa base PostgreSQL dans la région de Francfort. Le service web utilise l’offre gratuite de Render ; il peut s’endormir après une période sans trafic et mettre un moment à répondre au premier accès. PostgreSQL utilise le plus petit palier payant (`0.1c-256mb`) afin de conserver les données. Vérifiez le tarif affiché par Render avant de confirmer la création.

1. Envoyez le projet sur GitHub.
2. Dans Render, choisissez **New > Blueprint**, puis connectez le dépôt contenant `render.yaml`.
3. Vérifiez les ressources et leur coût, puis confirmez leur création.

Render génère `SECRET_KEY` et relie automatiquement `DATABASE_URL` à PostgreSQL. `TRUST_PROXY` est activé pour le proxy HTTPS de Render. Les variables SMTP restent à configurer séparément si vous souhaitez activer la réinitialisation du mot de passe par courriel.

Le déploiement crée une base vide : les données de `instance\presence.db` sur votre ordinateur ne sont pas copiées automatiquement. Exportez-les et migrez-les avant de basculer si vous souhaitez conserver les comptes et les classes déjà créés.
