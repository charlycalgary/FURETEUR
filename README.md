# Fureteur de contrats publics

Trouve les contrats publics attribués et les appels d'offres ouverts pour :

| Catégorie | Territoire |
|---|---|
| Nettoyage / conciergerie (janitorial, custodial, entretien ménager) | Alberta |
| Soudure / welding (services et équipements) | Alberta |
| Nettoyage commercial et industriel (janitorial, caretaking, lavage à pression, vitres, tapis, planchers) | Calgary, Airdrie, Okotoks, Banff, Canmore, Strathmore |
| Centres d'appels / de contact (anglophone, francophone, bilingue) | Tout le Canada |
| Prise de rendez-vous (appointment setting, réceptionniste virtuelle) | Tout le Canada |
| Cours de français (FSL, francisation, tutorat) | Tout le Canada |
| Préparation au TEF Canada et au TCF Canada | Tout le Canada |

## Ce que tu obtiens (fichier Excel)

- **Résumé** : nombre de contrats par onglet, contrats qui finissent bientôt, valeur totale, notes sur les sources.
- **Demandes actives (public et privé)** : toutes les demandes ouvertes, peu importe qui les fait. On y trouve les appels d'offres publics (en bleu), avec la date de clôture et le contact. On y trouve aussi les demandes privées récentes (45 jours par défaut) :
  - **Freelancer.com** : projets ouverts de centre d'appels, de prise de rendez-vous, de cours de français et de préparation TEF/TCF ;
  - **Reddit** : publications où quelqu'un cherche un de ces services (communautés de l'Alberta, de l'immigration, de l'apprentissage du français, des petites entreprises) ;
  - **Tes propres flux RSS**, ajoutés dans `flux_rss.txt` (voir plus bas).
- **Appels d'offres ouverts** : les offres actives, avec le donneur d'ouvrage, la date de clôture, la fin de contrat prévue et le contact de l'acheteur. En jaune : clôture dans 7 jours ou moins.
- **Un onglet par catégorie** : les contrats attribués, avec le donneur d'ouvrage, l'adjudicataire (gagnant), la valeur, les dates de début et de fin, les jours restants et le contact du décideur (nom, courriel, téléphone).
  - En jaune : contrat qui se termine dans 6 mois ou moins (une occasion de soumissionner bientôt).
  - En gris : contrat déjà terminé.

## Fonctionnement 24 h sur 24 (recommandé) : GitHub, gratuit, sans ordinateur allumé

Une fois installé, le fureteur tourne tout seul dans le nuage de GitHub :

- **Chaque heure** : il vérifie les appels d'offres ouverts et les demandes privées, puis il t'envoie par courriel les **10 meilleures offres**. Les nouvelles sont marquées 🆕 et placées en tête.
- **Chaque nuit** (vers 3 h 40) : il fait la recherche complète des contrats attribués et des dates de fin. Les nouveaux contrats trouvés te sont signalés par une notification GitHub.
- **Résultats toujours à jour** dans le dossier `resultats/` du dépôt. Les fichiers `.md` se lisent directement sur le téléphone, et les fichiers `.xlsx` se téléchargent.

### Étape 1 : créer un mot de passe d'application Gmail (5 min)

C'est ce qui permet au fureteur d'envoyer les courriels depuis ton compte Gmail.

1. Active la validation en deux étapes : https://myaccount.google.com/security
2. Va sur https://myaccount.google.com/apppasswords, crée un mot de passe nommé « Fureteur » et copie les 16 lettres.

### Étape 2 : créer le dépôt GitHub (10 min)

1. Crée un compte sur https://github.com, puis un nouveau dépôt nommé `fureteur`. Choisis **Public** : GitHub Actions est alors gratuit sans limite de minutes. Ton courriel et ton mot de passe restent cachés dans les « secrets ».
2. Sur ordinateur : **Add file > Upload files**, puis glisse tout le contenu du zip, **y compris le dossier `.github`**.
   Sur téléphone : **Add file > Create new file** pour chaque fichier. Tape le nom avec son chemin (par exemple `.github/workflows/fureteur.yml`) et colle son contenu.
3. Dans **Settings > Secrets and variables > Actions > New repository secret**, crée ces 3 secrets :

| Nom | Valeur |
|---|---|
| `SMTP_USER` | ton adresse Gmail qui envoie (par ex. charlycalgary@gmail.com) |
| `SMTP_PASS` | le mot de passe de 16 lettres de l'étape 1 |
| `EMAIL_TO` | l'adresse qui reçoit : charlycalgary@gmail.com (plusieurs adresses possibles, séparées par des virgules) |

4. Dans **Actions > Fureteur 24-7 > Run workflow**, lance un premier passage en mode `complet`. Il prend de 20 à 60 minutes.
   Le premier passage établit la base de référence. Les suivants marquent les NOUVEAUTÉS.
5. Pour recevoir les notifications de nouveaux contrats, installe l'application GitHub sur ton téléphone.

Pour modifier tes mots-clés ou tes flux Google Alertes, édite `fureteur.py` ou `flux_rss.txt` directement sur GitHub. La modification s'applique dès l'exécution suivante.

## Installation sur un ordinateur (option)

1. Installe Python 3.10 ou une version plus récente : https://www.python.org/downloads/ (sous Windows, coche « Add Python to PATH »).
2. Mets `fureteur.py` (et `Lancer_fureteur.bat` sous Windows) dans un dossier.

## Lancer

- **Windows** : double-clique sur `Lancer_fureteur.bat`.
- **Mac ou Linux** : ouvre un terminal dans le dossier, puis tape :

```
pip install pandas requests openpyxl
python3 fureteur.py
```

Le premier lancement télécharge plusieurs centaines de Mo de données ouvertes et prend de 10 à 30 minutes. Les lancements suivants réutilisent le dossier `cache_fureteur`. Supprime ce dossier pour avoir les données les plus récentes.

## Options utiles

```
python fureteur.py -c soudure nettoyage      # seulement certaines catégories
python fureteur.py --depuis 2026-01-01       # contrats qui finissent après cette date
python fureteur.py --tout                    # garder aussi les vieux contrats
python fureteur.py --sans seao proactive     # sauter les sources les plus lourdes
python fureteur.py --age-max 15              # demandes privées de 15 jours ou moins
python fureteur.py --sans reddit             # désactiver une source de demandes privées
python fureteur.py --seao-mois 24            # 24 mois de données du Québec (12 par défaut)
```

Pour changer un mot-clé, ou étendre la soudure ou le nettoyage à tout le Canada, modifie le bloc `CATEGORIES` en haut de `fureteur.py` : mets `"scope": "CA"` au lieu de `"AB"`.

## Ajouter Kijiji, Facebook et d'autres sites avec Google Alertes

Kijiji a supprimé ses flux RSS, et Kijiji comme Facebook interdisent la collecte automatique. Pour les surveiller quand même, passe par Google Alertes :

1. Va sur https://www.google.com/alerts et crée une alerte, par exemple : `"looking for a welder" Alberta`, `site:kijiji.ca cleaner Edmonton` ou `"cherche" "cours de français" Calgary`.
2. Dans les options, choisis **Diffuser sur : Flux RSS**.
3. Copie l'adresse du flux et colle-la dans `flux_rss.txt`, une adresse par ligne. Ce fichier est créé au premier lancement.

## Sources (publiques et gratuites)

1. **CanadaBuys** (fédéral) : avis d'attribution, historique des contrats et appels d'offres ouverts. Ces données incluent les avis de l'Alberta Purchasing Connection (« AB-... ») que CanadaBuys reprend.
2. **Divulgation proactive** des contrats fédéraux de plus de 10 000 $.
3. **Alberta Purchasing Connection** : pour chaque avis AB-, l'outil interroge l'APC pour trouver le gagnant et le montant. Si l'APC ne répond pas, la ligne indique « À vérifier sur l'APC » avec le lien de l'avis.
4. **Alberta** : contrats de service conclus sans appel d'offres (complément).
5. **Nouvelle-Écosse** : appels d'offres attribués (centres d'appels).
6. **Québec (SEAO)** : contrats conclus (centres d'appels, prise de rendez-vous, cours de français).
7. **Demandes privées** : Freelancer.com (API publique : le nom du client n'est pas affiché), Reddit (flux RSS publics de recherche), et tes flux Google Alertes.

## Limites à connaître

- **Ontario, Colombie-Britannique et autres provinces** : elles ne publient pas leurs attributions en données ouvertes. Seuls leurs contrats fédéraux y figurent.
- **Municipalités, écoles et santé en Alberta** : leurs offres sur l'APC sont couvertes. Leurs contrats donnés hors de l'APC ne le sont pas.
- **Contact** : c'est l'acheteur ou l'agent d'approvisionnement indiqué dans l'avis public. Les données ouvertes ne donnent pas de contact chez le gagnant.
- **Langue des centres d'appels** : l'outil la déduit des mots du titre et de la description.
- **Divulgation proactive** : elle n'indique pas le lieu des travaux. Pour l'Alberta, l'outil garde donc les fournisseurs dont le code postal commence par T.
- **Reddit depuis GitHub** : Reddit bloque souvent les serveurs infonuagiques. Si la note « reddit : 0 » revient sans cesse dans le Résumé, ajoute plutôt des Google Alertes, qui fonctionnent depuis GitHub.
- **Couverture** : aucun outil ne voit 100 % des demandes. Celles faites de bouche à oreille, par courriel privé, ou sur Facebook et Kijiji sans Google Alertes ne sont pas visibles.
- **Demandes privées** : une publication n'est retenue que si elle formule une demande (« cherche », « besoin », « looking for », « need », « recommend »...). Vérifie toujours le lien avant de répondre. Ces sites n'affichent pas les coordonnées : on répond sur la plateforme.
