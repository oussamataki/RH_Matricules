#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Script pour remplacer la colonne Matricule d'un fichier de pointage Excel
par le MAT du fichier CSV de référence.
"""

import csv
import xlrd
from xlutils.copy import copy
import sys
import os


def normalize_text(text, keep_spaces=True):
    """Normalise un texte : minuscules, sans accents, espaces/séparateurs simplifiés"""
    if not text:
        return ""
    text = str(text).lower().strip()
    # Remplacer les accents
    accents = {
        'é': 'e', 'è': 'e', 'ê': 'e', 'ë': 'e',
        'à': 'a', 'â': 'a', 'ä': 'a',
        'î': 'i', 'ï': 'i',
        'ô': 'o', 'ö': 'o',
        'ù': 'u', 'û': 'u', 'ü': 'u',
        'ç': 'c', 'á': 'a', 'í': 'i', 'ó': 'o', 'ú': 'u'
    }
    for acc, norm in accents.items():
        text = text.replace(acc, norm)
    # Remplacer underscores et traits d'union par des espaces
    text = text.replace('_', ' ').replace('-', ' ')
    # Simplifier les espaces multiples
    text = ' '.join(text.split())
    return text


def load_matricules(csv_path):
    """
    Charge le fichier CSV MATRICULES.csv
    Retourne un dictionnaire avec plusieurs clés possibles pour chaque employé
    """
    matricules = {}
    with open(csv_path, 'r', encoding='utf-8') as f:
        reader = csv.reader(f, delimiter=',')
        header = next(reader)  # Skip header: MAT,NOMS,PRENOMS
        for row in reader:
            if len(row) >= 3:
                mat = row[0].strip()
                nom = row[1].strip().lower()
                prenom = row[2].strip().lower()
                if mat and nom and prenom:
                    # Clé principale : (nom, prenom)
                    matricules[(nom, prenom)] = mat
                    # Clé combinée : "nom prenom"
                    matricules[f"{nom} {prenom}"] = mat
                    # Clé avec underscore
                    matricules[f"{nom}_{prenom}"] = mat
    return matricules


def find_matricule(nom_raw, prenom_raw, matricules):
    """
    Trouve le MAT correspondant à un employé donné.
    Essaie plusieurs méthodes de correspondance.
    """
    nom = normalize_text(nom_raw)
    prenom = normalize_text(prenom_raw) if prenom_raw else ""
    combined = f"{nom} {prenom}".strip() if prenom else nom

    # Méthode 1: Recherche par (nom, prenom)
    if prenom and (nom, prenom) in matricules:
        return matricules[(nom, prenom)]

    # Méthode 2: Recherche par "nom prenom" combiné
    if combined and combined in matricules:
        return matricules[combined]

    # Méthode 3: Si la colonne Nom contient "nom prénom" ensemble
    if nom and nom in matricules:
        return matricules[nom]

    # Méthode 4: Cas où le format Excel est "prénom nom" au lieu de "nom prénom"
    # (quand tout est dans une seule colonne)
    inverted = f"{prenom} {nom}".strip() if prenom else nom
    if inverted and inverted in matricules:
        return matricules[inverted]

    # Méthode 5: Si pas de prénom, essayer de splitter le nom en parties
    # et chercher une correspondance "nom_part1 nom_part2" -> (nom_part2, nom_part1)
    if not prenom and ' ' in nom:
        parts = nom.split()
        if len(parts) == 2:
            # Essayer les deux combinaisons : parts[0]=nom, parts[1]=prénom ET l'inverse
            nom_split, prenom_split = parts[0], parts[1]
            if (nom_split, prenom_split) in matricules:
                return matricules[(nom_split, prenom_split)]
            # Inverse : parts[1]=nom, parts[0]=prénom
            if (prenom_split, nom_split) in matricules:
                return matricules[(prenom_split, nom_split)]
            # Chercher dans les clés combinées
            combined_split = f"{nom_split} {prenom_split}"
            if combined_split in matricules:
                return matricules[combined_split]
            inverted_split = f"{prenom_split} {nom_split}"
            if inverted_split in matricules:
                return matricules[inverted_split]

    # Méthode 6: Recherche inversée - chercher dans toutes les clés
    for key, mat in matricules.items():
        if isinstance(key, str):
            key_norm = normalize_text(key)
            # Vérifier si c'est une clé combinée "nom prenom"
            if key_norm == combined:
                return mat
            # Vérifier si c'est l'inverse (prénom nom)
            if key_norm == inverted:
                return mat
            # Vérifier si le nom correspond (cas où nom Excel = "Nom Prénom" CSV)
            if key_norm.startswith(nom + ' ') and prenom and key_norm.endswith(prenom):
                return mat
            # Cas inverse : nom CSV commence par "el " ou autre particule
            if prenom and key_norm.endswith(f" {prenom}"):
                key_parts = key_norm.split()
                if len(key_parts) >= 2:
                    key_nom_csv = ' '.join(key_parts[:-1])  # Tout sauf le prénom
                    key_prenom_csv = key_parts[-1]
                    # Vérifier si le nom Excel est une version courte
                    if nom in key_nom_csv or key_nom_csv in nom:
                        return mat
        elif isinstance(key, tuple) and len(key) == 2:
            # Clé tuple (nom, prenom)
            key_nom, key_prenom = normalize_text(key[0]), normalize_text(key[1])
            if key_nom == nom and key_prenom == prenom:
                return mat
            # Cas où le nom Excel est combiné
            if prenom and f"{key_nom} {key_prenom}" == combined:
                return mat
            # Cas où le format est inversé dans Excel
            if prenom and f"{key_prenom} {key_nom}" == combined:
                return mat
            # Correspondance partielle : nom ou prénom similaire
            if prenom and key_prenom == prenom:
                # Même prénom, vérifier si le nom est similaire
                if nom in key_nom or key_nom in nom or soundex_like(nom, key_nom):
                    return mat
            # Cas où le nom Excel contient le nom CSV (ou inversement)
            if prenom and key_prenom in prenom:
                if nom in key_nom or key_nom in nom:
                    return mat

    # Méthode 7: Correspondance par prénom seulement + nom très similaire
    if prenom:
        matches = []
        for key, mat in matricules.items():
            if isinstance(key, str) and key.endswith(f" {prenom}"):
                matches.append((key, mat))
            elif isinstance(key, tuple) and len(key) == 2 and normalize_text(key[1]) == prenom:
                matches.append((key, mat))
        if len(matches) == 1:
            return matches[0][1]

    return None


def soundex_like(s1, s2):
    """
    Vérifie si deux chaînes sont similaires (pour gérer les variations orthographiques).
    Retourne True si les chaînes partagent les mêmes consonnes principales.
    """
    if not s1 or not s2:
        return False
    # Enlever les voyelles et comparer les consonnes
    vowels = 'aeiouy'
    s1_cons = ''.join(c for c in s1 if c not in vowels)
    s2_cons = ''.join(c for c in s2 if c not in vowels)
    # Vérifier si les 3-4 premières consonnes correspondent
    return s1_cons[:4] == s2_cons[:4] or s1_cons[:3] == s2_cons[:3]


def process_pointage(xls_path, csv_path, output_path):
    """
    Lit le fichier de pointage Excel, remplace Matricule par MAT
    et sauvegarde le résultat en conservant le formatage original.
    """
    # Charger les correspondances de matricules
    matricules = load_matricules(csv_path)
    print(f"Chargé {len(matricules)} entrées de matricules depuis {csv_path}")

    # Ouvrir le fichier Excel de pointage
    wb = xlrd.open_workbook(xls_path, formatting_info=True)
    sh = wb.sheet_by_index(0)

    # Trouver l'index de la colonne Matricule
    header_row = [sh.cell_value(0, col).lower().strip() for col in range(sh.ncols)]
    print(f"Colonnes trouvées: {header_row}")

    try:
        matricule_idx = header_row.index('matricule')
    except ValueError:
        print("ERREUR: Colonne 'Matricule' non trouvée dans le fichier Excel")
        sys.exit(1)

    nom_idx = header_row.index('nom') if 'nom' in header_row else None
    prenom_idx = header_row.index('prénom') if 'prénom' in header_row else None

    # Si prénom n'est pas trouvé, essayer sans accent
    if prenom_idx is None:
        prenom_idx = header_row.index('prenom') if 'prenom' in header_row else None

    print(f"Index Matricule: {matricule_idx}, Nom: {nom_idx}, Prenom: {prenom_idx}")

    # COPIER le classeur pour préserver le formatage (styles, largeurs, etc.)
    from xlutils.copy import copy
    out_wb = copy(wb)
    out_sh = out_wb.get_sheet(0)

    # Compteurs
    replacements = 0
    not_found = set()

    # Parcourir les lignes (sauf en-tête)
    for row_idx in range(1, sh.nrows):
        nom_raw = sh.cell_value(row_idx, nom_idx) if nom_idx is not None else ""
        prenom_raw = sh.cell_value(row_idx, prenom_idx) if prenom_idx is not None else ""

        new_mat = find_matricule(nom_raw, prenom_raw, matricules)

        if new_mat:
            # Écrire le nouveau matricule en conservant le style de la cellule
            out_sh.write(row_idx, matricule_idx, new_mat)
            replacements += 1
        else:
            # Employer non trouvé - on garde l'ancien matricule
            old_mat = sh.cell_value(row_idx, matricule_idx)
            not_found.add((str(nom_raw), str(prenom_raw), str(old_mat)))

    # Sauvegarder le fichier de sortie
    out_wb.save(output_path)

    # Rapport
    print(f"\n=== RAPPORT ===")
    print(f"Fichier de sortie: {output_path}")
    print(f"Lignes traitées: {sh.nrows - 1} (hors en-tête)")
    print(f"Matricules remplacés: {replacements}")
    print(f"Employés non trouvés: {len(not_found)}")

    if not_found:
        print("\nEmployés non trouvés (nom, prenom, ancien_matricule):")
        for nom, prenom, old_mat in sorted(not_found):
            print(f"  - {nom} | {prenom} (mat: {old_mat})")


if __name__ == '__main__':
    # Chemins par défaut
    script_dir = os.path.dirname(os.path.abspath(__file__))
    xls_path = os.path.join(script_dir, 'Pointage Du 20 janvier Jusq\'au 20 Février.xls')
    csv_path = os.path.join(script_dir, 'MATRICULES.csv')

    # Générer un nom de fichier unique avec timestamp
    import datetime
    timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    output_path = os.path.join(script_dir, f'Pointage_Mat_Update_{timestamp}.xls')

    # Vérifier que les fichiers existent
    if not os.path.exists(xls_path):
        print(f"ERREUR: Fichier Excel non trouvé: {xls_path}")
        sys.exit(1)

    if not os.path.exists(csv_path):
        print(f"ERREUR: Fichier CSV non trouvé: {csv_path}")
        sys.exit(1)

    print(f"Fichier Excel: {xls_path}")
    print(f"Fichier CSV: {csv_path}")
    print(f"Sortie: {output_path}")
    print()

    process_pointage(xls_path, csv_path, output_path)
