@{
    # Adresse de l'API, terminée par /api
    ApiBase = 'https://A_COMPLETER/api'

    # Destination des sauvegardes, hors du dossier du script.
    # Sur le réseau : \\serveur\partage\dossier. Jamais de lecteur mappé (Z:), invisible pour SYSTEM.
    BackupRoot = 'D:\A_COMPLETER\Mercator'

    # Jours de conservation (0 = ne rien supprimer)
    RetentionDays = 30

    CreateZip = $true
    RemoveFolderAfterZip = $false

    # Délai maximal d'une requête, en secondes
    TimeoutSec = 300

    # Laisser vide sauf si le serveur doit passer par un proxy : 'http://proxy:3128'
    Proxy = ''
}
