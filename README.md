# Suivi clients

Application Streamlit pour suivre les dossiers de vente de véhicules : étapes à cocher, fiche client, relances, dossiers bloqués et mails préparés pour Outlook à partir de tes modèles `.oft`. Les données sont stockées dans un fichier Excel.

## Contenu du dossier

| Fichier | Rôle |
|---|---|
| `suivi.py` | l'application |
| `mails.py` | lecture et remplissage des modèles Outlook (doit rester à côté de `suivi.py`) |
| `modeles/` | tes modèles Outlook `.oft` (voir « Les mails liés aux étapes »). **Contient des adresses internes : garde le dépôt GitHub privé.** |
| `requirements.txt` | les modules Python à installer |
| `clients.xlsx` | ton fichier de suivi (**à ne jamais mettre sur GitHub**) |
| `pieces_jointes/` | le mandat vierge et le RIB, joints automatiquement aux mails (**jamais de documents personnels de clients**) |

## Installation et lancement (sur ton ordinateur)

1. Installe Python 3.10 ou plus récent.
2. Dans un terminal, place-toi dans le dossier du projet puis installe les modules :
   ```
   pip install -r requirements.txt
   ```
3. Lance l'application :
   ```
   streamlit run suivi.py
   ```
   Si la commande `streamlit` n'est pas reconnue : `python -m streamlit run suivi.py`.
4. L'app s'ouvre dans le navigateur. Si `clients.xlsx` n'est pas dans le dossier, elle propose d'importer ton fichier ou de partir d'un tableau vide.

## Où sont enregistrées les données ?

- Le fichier utilisé est indiqué dans la barre latérale : **« Chemin du fichier Excel »**. Par défaut `clients.xlsx`, dans le dossier d'où l'app est lancée. Tu peux saisir un chemin complet, par exemple `C:\Users\TonNom\Documents\clients.xlsx`.
- Avec la **sauvegarde automatique** cochée, chaque modification est écrite dans le fichier. Une copie de sécurité `clients.bak.xlsx` est faite avant chaque sauvegarde.
- Ferme le fichier dans Excel pendant que tu utilises l'app, sinon la sauvegarde échoue.
- **Sur Streamlit Cloud**, le fichier est enregistré sur le serveur et **disparaît au redémarrage de l'app**. Télécharge-le avec le bouton « ⬇️ Télécharger » (onglet Suivi) en fin de journée. Voir la section « Données personnelles ».

## Les onglets

**📋 Suivi** : tableau de tous les dossiers, avec cases à cocher pour chaque étape.
- Recherche par nom, prénom, châssis, immat, mail ou téléphone.
- Filtres : prochaine étape, dossiers en cours / annulés / tous, terminés masqués, bloqués, à relancer.
- Colonnes calculées : progression, prochaine étape, jours sans avancée, date de relance.

**👤 Fiche client** : tout sur un écran pendant un appel.
- Étapes à cocher avec leur date, enregistrées dès que tu coches.
- Informations, téléphone, mail et notes.
- Boutons rapides : « Contacté aujourd'hui », « Rappeler demain / dans 3 jours / dans 1 semaine ».
- Annulation d'un dossier (avec motif) et réactivation.

**➕ Nouveau client** : formulaire d'ajout avec contrôles de saisie et détection des doublons.

**✉️ Mail** : prépare un mail à partir d'un modèle.
1. Choisis le client et le modèle (voir ci-dessous).
2. Complète si besoin (civilité, marque, durée de garantie), vérifie les destinataires et l'aperçu.
3. Clique sur « 📨 Télécharger le brouillon Outlook » puis ouvre le fichier `.eml` : le mail s'affiche dans Outlook, tu peux encore modifier le texte avant d'envoyer.
4. Clique sur « ✅ Noter ce mail comme envoyé » : l'application retient que ce mail est fait.

L'application **n'envoie rien toute seule** : tu relis et envoies le mail toi-même.

## Les mails liés aux étapes

Quand tu coches une étape (dans le tableau ou dans la fiche), un bandeau propose le mail correspondant. Un clic sur « ✉️ Préparer ce mail » présélectionne le client et le modèle dans l'onglet Mail. Les étapes franchies depuis moins de 14 jours sans mail noté apparaissent dans le tableau de bord (« Mails à envoyer ») et dans la fiche client.

| Étape cochée | Mail proposé |
|---|---|
| BDC envoyé | Documents à retourner |
| BDC signé | Accusé de réception du BDC signé |
| Paiement | Confirmation de réception du paiement |
| Garantie Spoticar | Garanties Spoticar Premium |
| Carte grise | Information de livraison : Poissy, Sochaux ou Hordain (mail au client) ; Rennes, Vitrolles ou Mulhouse (mail au site). Le bon modèle est présélectionné d'après le « Centre de livraison » de la fiche client. |
| (à la demande) | Documents de financement, Processus de réclamation, Rappel des standards de reconditionnement |

Pour changer l'étape d'un mail, modifie `etape` dans la liste `MODELES` de `mails.py`.

**Les modèles** sont lus directement dans les fichiers `.oft` du dossier `modeles/`. Si tu modifies un modèle dans Outlook, enregistre-le de nouveau en `.oft` et remplace le fichier. Un `.oft` ajouté au dossier apparaît dans la liste sous le nom « (modèle ajouté) », sans remplissage automatique. L'application remplace dans les modèles :

- l'immatriculation, le châssis, le nom du client et son numéro de téléphone / mail (Mulhouse) ;
- « Monsieur / Madame » (choix dans l'onglet Mail) ;
- la marque / modèle et la durée de garantie (à saisir pour le mail Garantie).

Les adresses « À », « Cc » et « Cci » viennent du modèle ; pour les mails destinés au client, « À » est l'adresse du client. Tu peux tout modifier avant de télécharger.

**Pièces jointes** : celles du modèle (fiche de réclamation, standard VO) sont proposées. Les mails de livraison parlent d'une attestation de livraison jointe : dépose-la dans `pieces_jointes/` avec « attestation » dans son nom, elle sera cochée par défaut.

**📊 Tableau de bord** : dossiers en cours, terminés, bloqués, relances, étapes en attente, et cas à surveiller (mails à envoyer, BDC signé sans paiement, payé sans facture, etc.).

**🗑️ Supprimer** : suppression définitive. Pour un dossier perdu, préfère « Annuler » dans la fiche client, qui garde l'historique.

## Les colonnes du fichier Excel

Colonnes d'origine : `NOM`, `PRENOM`, `CHASSY`, `IMMAT`, puis les étapes en OUI / NON : `VEHICULE_PROCHE` (information), `BDC_ENVOYE`, `BDC_SIGNE`, `COMMANDE_VISEE`, `PAIEMENT`, `ADMIN_EFFICOM`, `GARANTIE_SPOTICAR`, `FACTURE_DCSNT`, `CARTE_GRISE`.

Colonnes ajoutées automatiquement par l'application :

| Colonne | Contenu |
|---|---|
| `EMAIL`, `TELEPHONE` | coordonnées du client |
| `NOTES` | notes libres |
| `CENTRE` | centre de livraison du client (sert à choisir le mail de livraison) |
| `MAILS` | mails notés comme envoyés, avec la date (ex. `paiement 28/11/2026`) |
| `STATUT` | `EN COURS` ou `ANNULÉ / PERDU` |
| `MOTIF_ANNULATION` | motif d'annulation, facultatif |
| `DERNIER_CONTACT`, `RELANCE_LE` | dates de suivi (JJ/MM/AAAA) |
| `DATE_<ÉTAPE>` | date à laquelle chaque étape a été cochée |

Ton fichier existant est repris tel quel. Les colonnes ajoutées apparaissent au premier enregistrement. Les anciens dossiers n'ont pas de dates : ils ne seront signalés « bloqués » qu'après une nouvelle étape cochée.

## Règles de calcul

- **Véhicule proche** : c'est une simple information sur la commande. Elle n'entre ni dans la progression (8 étapes), ni dans la prochaine étape, ni dans « terminé », ni dans « bloqué ». Elle reste visible (colonne « Véhicule proche (info) », case dans la fiche) et pré-coche la partie « commande pour un proche » du mail « documents à retourner ».
- **Prochaine étape** : la première étape de progression encore à NON, dans l'ordre de la liste `STEPS` en haut de `suivi.py`. Modifie cette liste pour changer l'ordre ; `INFO_STEPS` liste les colonnes d'information qui ne comptent pas.
- **Dossier bloqué** : aucune nouvelle étape cochée depuis plus de 7 jours (réglable dans la barre latérale). Les dossiers terminés ou annulés ne sont jamais bloqués.
- **Relance à faire** : date de relance aujourd'hui ou dépassée, sur un dossier non annulé.

## Contrôles de saisie

- **Immat** : mise en forme `AB-123-CD`. Un autre format donne un avertissement.
- **Châssis** : 17 caractères, sans I, O ni Q. Sinon l'enregistrement est refusé, sauf si tu coches « enregistrer quand même ».
- **Téléphone** : mis en forme `06 12 34 56 78` (le 0 de tête perdu par Excel est récupéré).
- **Doublons** : une immat ou un châssis déjà utilisé est refusé, sans tenir compte de la casse, des tirets ni des espaces.

## Personnaliser

En haut de `suivi.py` :
- `STEPS` et `LABELS` : les étapes et leur ordre.
- `STALE_DAYS_DEFAULT` : le délai avant qu'un dossier soit « bloqué ».
- `IBAN`, `SIGNATURE`, `CENTRES` : l'IBAN, la signature et les adresses des centres, utilisés par le mail « documents à retourner » (le seul dont le texte est écrit dans `mail_body`).
- `MAIL_RAPPEL_JOURS` : durée pendant laquelle une étape franchie sans mail noté est signalée.

Dans `mails.py` : la liste `MODELES` (étape, texte à remplacer pour chaque modèle).

## Données personnelles et sécurité

Le fichier contient des données personnelles de clients (noms, immatriculations, châssis, mails, téléphones).

- **Ne mets jamais `clients.xlsx` sur GitHub.** Ajoute un fichier `.gitignore` contenant :
  ```
  clients*.xlsx
  ```
- **Garde le dépôt GitHub privé** : les modèles Outlook contiennent des adresses internes (sites de livraison, boîte d'équipe).
- **Ne mets pas de documents personnels de clients** (pièces d'identité, justificatifs de domicile, permis) dans l'application ni dans `pieces_jointes/`.
- L'application **n'a pas de mot de passe**. Ne la publie pas avec un lien ouvert : toute personne qui a le lien verrait le tableau.
- **Streamlit Cloud** : l'hébergeur ne précise pas dans quel pays sont ses serveurs, et sa documentation ne mentionne pas le RGPD. Avant de l'utiliser avec de vraies données clients, fais valider l'outil par ton service informatique ou ton délégué à la protection des données (DPO).
- Le plus sûr est de lancer l'application **sur l'ordinateur de l'entreprise**, avec le fichier dans un dossier de l'entreprise.

## Problèmes fréquents

| Message ou symptôme | Solution |
|---|---|
| `ModuleNotFoundError` | `pip install -r requirements.txt`. Sur Streamlit Cloud, vérifie que `requirements.txt` contient `openpyxl`, puis « Reboot app ». |
| « Sauvegarde impossible » | Le fichier est ouvert dans Excel : ferme-le. |
| Les modifications disparaissent le lendemain | Tu es sur Streamlit Cloud : télécharge le fichier en fin de journée, ou lance l'app sur ton ordinateur. |
| Le brouillon `.eml` ne s'ouvre pas dans Outlook | Ouvre-le avec « Ouvrir avec » > Outlook. Pour le mail « documents à retourner », le bloc « Copier le texte à la main » donne le texte à coller. |
| « modèle(s) Outlook introuvable(s) » | Dépose les `.oft` dans le dossier `modeles/`, à côté de `suivi.py`. |
| Le « Cci » n'apparaît pas dans le brouillon | Ajoute l'adresse à la main dans Outlook (champ Cci) : l'app la montre dans la zone « Cci ». |
