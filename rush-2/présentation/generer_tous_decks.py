"""
Lance la génération des 3 decks PowerPoint en une seule commande.

Usage :
    python présentation/generer_tous_decks.py
    (depuis le dossier rush-2)
"""

import sys
from pathlib import Path

# S'assurer que le dossier présentation est dans le path
sys.path.insert(0, str(Path(__file__).resolve().parent))

from deck_manager    import generer as gen_manager
from deck_pharmacien import generer as gen_pharmacien
from deck_owner      import generer as gen_owner

if __name__ == "__main__":
    print("=" * 55)
    print("  Génération des 3 decks PowerPoint — Pharma")
    print("=" * 55)

    gen_manager()
    gen_pharmacien()
    gen_owner()

    print("=" * 55)
    print("  Tous les decks ont été générés avec succès !")
    print("  → rush-2/présentation/01_Deck_Manager.pptx")
    print("  → rush-2/présentation/02_Deck_Pharmacien_Acheteur.pptx")
    print("  → rush-2/présentation/03_Deck_Owner.pptx")
    print("=" * 55)
