# Activer les demandes de modification (5 minutes, une seule fois)

Les demandes des employés arrivent dans une feuille Google qui t'appartient. C'est gratuit.

1. Va sur https://sheets.new (connecté à ton compte Google). Une feuille vide s'ouvre. Nomme-la par exemple « Demandes horaires ».
2. Menu **Extensions > Apps Script**. Efface tout le texte de l'éditeur et colle le contenu du fichier `Code.gs` (dans le dépôt GitHub, dossier `demandes`). Clique sur l'icône **Enregistrer**.
3. En haut à droite : **Déployer > Nouveau déploiement**. Clique sur la roue dentée à côté de « Sélectionner le type » et choisis **Application Web**.
   - Description : Demandes
   - Exécuter en tant que : **Moi**
   - Qui a accès : **Tout le monde**
4. Clique sur **Déployer**. Google demande d'autoriser l'accès : choisis ton compte, puis « Paramètres avancés » > « Accéder à … (non sécurisé) » > **Autoriser**. C'est ton propre script, il n'écrit que dans cette feuille.
5. Copie l'**URL de l'application Web** (elle se termine par `/exec`) et envoie-la à Claude, qui l'ajoute au site.

Ensuite :
- Les employés touchent le crayon d'un jour pour envoyer une demande.
- Dans l'espace gérant, l'onglet **Demandes** les liste avec Valider / Refuser. La première fois que tu ouvres cet onglet, le service retient ta clé de gérant : personne d'autre ne peut lire ni valider les demandes.
- Toutes les demandes restent aussi visibles dans ta feuille Google, onglet « Demandes ».
