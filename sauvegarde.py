"""sauvegarde.py — Sauvegarde résiliente du classeur consolidé.

Le classeur « User_Workstation_App_Associations_Consolidated.xlsx » réside
dans un dossier OneDrive : sa sauvegarde peut être momentanément refusée
(PermissionError) pendant quelques secondes, le temps que OneDrive le
synchronise ou qu'un antivirus l'analyse. Ce verrou est TRANSIENT : il
suffit d'attendre et de réessayer.

Ce module centralise la relance (retry) afin que tous les scripts de la
chaîne réagissent de la même façon au lieu d'interrompre le traitement
complet sur un verrouillage passager. La sauvegarde openpyxl ne modifie
pas le classeur en mémoire : réessayer est sans risque pour les données.

Usage type :

    from sauvegarde import sauvegarder_avec_retry
    ...
    sauvegarder_avec_retry(wb, WORKBOOK)

Toute exception autre que PermissionError est relayée immédiatement : un
bug réel ne doit jamais être masqué par des relances.
"""

import time

# Paramètres de relance : 8 tentatives au maximum, délai initial de 1 s,
# doublé à chaque échec et plafonné à 30 s. Attente totale maximale
# d'environ 1 min 31 s avant l'échec final.
TENTATIVES_MAX = 8
DELAI_INITIAL = 1.0    # secondes avant la 2e tentative
MULTIPLICATEUR = 2.0   # backoff exponentiel
DELAI_MAX = 30.0       # plafond par relance


def sauvegarder_avec_retry(wb, chemin):
    """Sauvegarde `wb` vers `chemin`, avec relances sur verrouillage.

    Retourne normalement dès que la sauvegarde réussit. Sur un
    PermissionError (fichier verrouillé : OneDrive en synchronisation,
    antivirus, classeur ouvert dans Excel...), attend un délai croissant
    puis réessaie, jusqu'à TENTATIVES_MAX tentatives. Si toutes échouent,
    lève une RuntimeError explicite. Toute autre exception est relayée
    immédiatement, sans relance.
    """
    delai = DELAI_INITIAL
    for essai in range(1, TENTATIVES_MAX + 1):
        try:
            wb.save(chemin)
            if essai > 1:
                print(f"  Sauvegarde réussie à la tentative {essai}.",
                      flush=True)
            return
        except PermissionError:
            if essai == TENTATIVES_MAX:
                raise RuntimeError(
                    f"Sauvegarde impossible après {TENTATIVES_MAX} "
                    f"tentatives : le classeur « {chemin} » demeure "
                    "verrouillé par un autre programme.\n"
                    "  Fermez le classeur dans Excel (s'il est ouvert), "
                    "attendez la fin de la synchronisation OneDrive, puis "
                    "relancez le script. Classeur NON sauvegardé."
                ) from None
            print(f"  AVERTISSEMENT — sauvegarde refusée : classeur "
                  f"verrouillé (PermissionError). Nouvelle tentative dans "
                  f"{delai:.0f} s (essai {essai + 1}/{TENTATIVES_MAX})...",
                  flush=True)
            print("  Si le classeur est ouvert dans Excel, fermez-le; "
                  "sinon, il s'agit probablement d'une synchronisation "
                  "OneDrive ou d'une analyse antivirus en cours.",
                  flush=True)
            time.sleep(delai)
            delai = min(delai * MULTIPLICATEUR, DELAI_MAX)
