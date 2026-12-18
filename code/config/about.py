"""
Informations affichées dans la fenêtre À propos.

Modifier ce fichier pour changer les organismes, les auteurs, la licence,
le texte de soutien, le financement ou les logos, sans toucher à l'interface.
"""

ORGANISATION = "UMR CARRTEL (INRAE / USMB)"
AUTHORS = "Anatole Aubin et Quentin Godeaux"
LICENSE_NAME = "GPL-3.0"

# Texte de soutien institutionnel (affiché sous les logos).
SPONSOR_TEXT = (
    "Projet soutenu par le ministère chargé de l'Enseignement supérieur et de la Recherche"
)

# Financement : laisser vide pour ne rien afficher.
FUNDING_TEXT = ""

# Logos, dans l'ordre d'affichage. Fichiers dans code/assets/.
# Le second élément indique un logo sans version blanche : il est posé sur fond blanc.
LOGOS = [
    ("logo_carrtel_blanc.png", False),
    ("logo_usmb_blanc.png", False),
    ("logo_inrae_blanc.png", False),
    ("anglaisbleu_tif.jpg", True),
    ("logo-Ministere-charge-enseignement-superieur-et-recherche_RVBp.jpg", True),
]
