# Export Mercator

Sauvegarde automatique d'une instance [Mercator](https://github.com/sourcentis/mercator) par son API REST, sous Windows.

Chaque exécution produit un **référentiel de crise consultable hors ligne** : si Mercator ou le réseau est indisponible, la cartographie du système d'information reste lisible dans un simple navigateur.

![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1-5391FE)
![Windows Server](https://img.shields.io/badge/Windows-Server-0078D4)
![Mercator API REST](https://img.shields.io/badge/Mercator-API%20REST-4F9B9F)

📖 **Tutoriel pas à pas, avec une démonstration Mercator arrêté :** [Garder sa cartographie Mercator hors ligne pour le PCA](https://www.gabinhocity.eu/nis-2-cartographie-hors-ligne-mercator-pca/) (en ligne à partir du 25 janvier 2027)

**Sommaire** : [Fonctions](#fonctions) · [Prérequis](#prérequis) · [Installation](#installation) · [Configuration](#configuration) · [Résultat](#résultat) · [Compte SYSTEM](#compte-system) · [Dépannage](#dépannage) · [Sécurité](#sécurité) · [Limites](#limites)

## Fonctions

- Export des ressources de l'API en **JSON** (réponse brute), **CSV** et **HTML** avec recherche intégrée.
- Page des **dépendances** : pour chaque application, ses serveurs, ses bases, ses processus, ses prestataires avec leur contact, et ses RTO et RPO.
- Téléchargement des rapports **Word et Excel** générés par Mercator.
- Index de crise par sauvegarde et index de l'historique.
- Archive ZIP et suppression automatique des anciennes sauvegardes.
- Exécution en tâche planifiée sous le compte **SYSTEM**, avec mot de passe chiffré.
- Nouvelles tentatives en cas d'erreur réseau, d'erreur serveur ou de limite de requêtes atteinte, et reconnexion si le jeton n'est plus accepté.
- Journal détaillé et codes de sortie exploitables par une supervision.

## Prérequis

- Un serveur Windows avec PowerShell 5.1 et un accès administrateur pour l'installation.
- Une instance Mercator joignable depuis ce serveur, avec l'API active (Laravel Passport).
- Un compte Mercator dédié, par exemple `backup-mercator`, avec la lecture des ressources à sauvegarder et l'accès aux rapports. Aucun droit d'écriture n'est nécessaire.

### Droits du compte API

Donner **deux rôles** au compte :

1. `Auditor`, fourni avec Mercator ;
2. un rôle à créer, par exemple `Lecture DHCP et DNS`, avec seulement `list` et `show` pour les serveurs DHCP et DNS (partie Infrastructure Logique).

Le rôle `Auditor` seul ne lit pas ces deux ressources : la sauvegarde se termine alors en partiel (code `0x2`) avec deux erreurs `HTTP 403`. Constaté avec Mercator 2026.12.28.

## Installation

**1. Copier les fichiers** dans un dossier local réservé à cet usage, par exemple `C:\Mercator\Script`.

| Fichier | Rôle |
| --- | --- |
| `Mercator.config.psd1` | Configuration |
| `Installer_Tache_Mercator.ps1` | Installation, à lancer une fois |
| `Backup_Mercator_Complet.ps1` | Sauvegarde, lancée par la tâche planifiée |

**2. Remplir la configuration** : au minimum `ApiBase` et `BackupRoot` dans `Mercator.config.psd1`.

**3. Lancer l'installateur** dans PowerShell ouvert **en administrateur** :

```powershell
cd C:\Mercator\Script
powershell -ExecutionPolicy Bypass -File .\Installer_Tache_Mercator.ps1 -Heure 02:00
```

L'installateur :

1. réserve le dossier du script à SYSTEM et aux administrateurs ;
2. demande les identifiants du compte API et les chiffre ;
3. teste la destination et la connexion **sous le compte SYSTEM** ;
4. crée la tâche quotidienne, seulement si le test réussit.

**4. Lancer une première sauvegarde** sans attendre l'heure prévue :

```powershell
Start-ScheduledTask -TaskName 'Sauvegarde Mercator'
```

### Mettre à jour

Remplacer `Backup_Mercator_Complet.ps1` par la nouvelle version, dans PowerShell ouvert en administrateur. La configuration, le mot de passe et la tâche planifiée sont conservés.

### Modifier l'installation

Relancer l'installateur pour changer le mot de passe ou l'heure.

| Option | Effet | Défaut |
| --- | --- | --- |
| `-Heure` | Heure de lancement quotidien (`HH:mm`) | `02:00` |
| `-NomTache` | Nom de la tâche planifiée | `Sauvegarde Mercator` |
| `-GarderIdentifiants` | Conserve le mot de passe déjà enregistré | non |

## Configuration

| Paramètre | Description | Valeur fournie |
| --- | --- | --- |
| `ApiBase` | Adresse de l'API, terminée par `/api` | à compléter |
| `BackupRoot` | Destination, en dehors du dossier du script | à compléter |
| `RetentionDays` | Jours de conservation, `0` pour tout garder | `30` |
| `CreateZip` | Crée une archive ZIP | `$true` |
| `RemoveFolderAfterZip` | Ne garde que l'archive ZIP | `$false` |
| `TimeoutSec` | Délai maximal d'une requête, en secondes | `300` |
| `Proxy` | Proxy éventuel, par exemple `http://proxy:3128` | vide |

Les listes de ressources et de rapports sont au début de `Backup_Mercator_Complet.ps1` : `$Endpoints`, `$Reports`, `$OptionalEndpoints` et `$OptionalReports`. Le rapport complet `report/cartography` y est désactivé ; retirer le `#` devant sa ligne pour l'activer.

## Résultat

```text
BackupRoot
├── index.html                          Historique des sauvegardes
├── Mercator_2026-01-15_02-00-00.zip    Archive
└── 2026-01-15_02-00-00
    ├── index.html                      Index de crise : ouvrir ce fichier
    ├── synthese.csv                    État de chaque export
    ├── controle.json                   Bilan pour la supervision
    ├── BackupMercator.log
    ├── JSON
    ├── CSV
    ├── HTML                            Fiches et dependances.html
    ├── RAPPORTS                        Fichiers Word et Excel
    └── ERRORS                          Diagnostic des rapports invalides
```

Pendant une crise, commencer par le lien **Dépendances** de l'index : une recherche sur un serveur, une adresse IP ou un prestataire donne les applications touchées.

<details>
<summary><strong>Données exportées</strong></summary>

| Domaine | Contenu |
| --- | --- |
| Écosystème | Entités, relations |
| Métier | Macro-processus, processus, activités, opérations, tâches, acteurs, informations |
| Applications | Blocs, applications, services, modules, bases de données, flux |
| Administration | Zones d'administration, annuaires, forêts AD, domaines, utilisateurs d'administration |
| Infrastructure logique | Réseaux, sous-réseaux, passerelles, commutateurs, routeurs, équipements de sécurité, DHCP, DNS, clusters, serveurs logiques, sauvegardes, flux, conteneurs, certificats, VLAN |
| Infrastructure physique | Sites, bâtiments, baies, zones, serveurs, postes, stockage, périphériques, téléphones, commutateurs, routeurs, Wi-Fi, équipements de sécurité, liens, WAN, MAN, LAN |
| Sécurité et RGPD | Contrôles de sécurité, traitements de données |
| Mercator | Utilisateurs, rôles, cartographes, permissions, périmètres, requêtes, graphes, liste des documents |

</details>

## Compte SYSTEM

Un script qui fonctionne dans votre session peut échouer sous SYSTEM. Trois points à connaître :

- **Mot de passe.** Un fichier créé avec `Export-Clixml` n'est lisible que par l'utilisateur qui l'a créé. L'installateur crée donc `mercator_cred.dat`, chiffré pour la machine. Ce fichier est inutilisable sur un autre serveur.
- **Partage réseau.** Utiliser `\\serveur\partage`, jamais un lecteur mappé comme `Z:`. SYSTEM se présente avec le compte ordinateur `DOMAINE\SERVEUR$`, qui doit avoir le droit Modifier sur le partage et sur le dossier.
- **Certificat interne.** L'autorité de certification doit être dans le magasin de l'ordinateur local (`certlm.msc`), pas dans celui de l'utilisateur.

## Dépannage

Le journal est dans le sous-dossier `Logs` du script. Il est écrit même si la destination est inaccessible.

Pour tester sans rien exporter, dans PowerShell en administrateur :

```powershell
powershell -ExecutionPolicy Bypass -File .\Backup_Mercator_Complet.ps1 -TestOnly
```

Ce test utilise votre compte. Pour tester sous SYSTEM, relancer l'installateur avec `-GarderIdentifiants`.

| Code de la tâche | Signification |
| --- | --- |
| `0x0` | Sauvegarde complète |
| `0x1` | Arrêt : configuration, destination, connexion ou erreur imprévue |
| `0x2` | Sauvegarde partielle : consulter `synthese.csv` |

| Message | Piste |
| --- | --- |
| `Identifiants illisibles` | Le fichier vient d'un autre serveur : relancer l'installateur |
| `HTTP 400` à l'authentification | Identifiant ou mot de passe refusé par Mercator |
| `HTTP 403` sur une ressource | Droit de lecture manquant : voir [Droits du compte API](#droits-du-compte-api) |
| `Jeton refuse` (`HTTP 401`) | Mercator a redémarré ou le jeton a expiré : le script se reconnecte seul |
| `HTTP 429` | Limite de requêtes atteinte : le script attend puis recommence |
| `Certificat non approuve` | Importer l'autorité dans le magasin de l'ordinateur local |
| `Dossier de sauvegarde inaccessible` | Vérifier le chemin et les droits du compte `SERVEUR$` |

L'état `IGNORE` signale une ressource facultative refusée (403) ou absente de la version installée (404), ou un rapport CVE indisponible. Il ne met pas la tâche en échec.

## Sécurité

- **Les sauvegardes décrivent tout le système d'information et ne sont pas chiffrées.** Restreindre l'accès à `BackupRoot`.
- Utiliser une adresse HTTPS : en HTTP, le mot de passe circule en clair.
- `mercator_cred.dat` est protégé par les droits du dossier du script. Ne pas les élargir.
- Ne jamais publier `mercator_cred.dat`, `Logs` ni la configuration remplie.

## Limites

- Les dépendances demandent une requête par application et par serveur logique. Avec une grande cartographie, la limite de requêtes de Mercator allonge la sauvegarde.
- Les fichiers joints aux documents ne sont pas téléchargés, seule leur liste est exportée.
- Aucune restauration automatique dans Mercator. Cet export complète la sauvegarde de la base de données, il ne la remplace pas.
- Les anciennes sauvegardes ne sont supprimées qu'après une sauvegarde complète. Si les sauvegardes restent partielles, surveiller l'espace disque.

## Auteur

[@gabinhocity](https://github.com/gabinhocity)

Projet indépendant, basé sur l'API de [Mercator](https://github.com/sourcentis/mercator).

## Licence

Distribué sous licence [MIT](LICENSE).
