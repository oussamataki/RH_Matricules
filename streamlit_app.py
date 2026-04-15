#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Streamlit application for replacing employee IDs (matricules) in Excel timesheet files
with standardized MAT codes from a reference CSV file.
"""

import csv
import datetime
import os
import io
import xlrd
from xlutils.copy import copy

import streamlit as st
import pandas as pd


def normalize_text(text):
    """Normalize text: lowercase, remove accents, simplify spaces/separators"""
    if not text:
        return ""
    text = str(text).lower().strip()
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
    text = text.replace('_', ' ').replace('-', ' ')
    text = ' '.join(text.split())
    return text


def load_matricules(csv_content):
    """Load MATRICULES.csv content and return dictionary with multiple key formats"""
    matricules = {}
    lines = csv_content.decode('utf-8').splitlines()
    reader = csv.reader(lines, delimiter=',')
    next(reader)  # Skip header
    for row in reader:
        if len(row) >= 3:
            mat = row[0].strip()
            nom = row[1].strip().lower()
            prenom = row[2].strip().lower()
            if mat and nom and prenom:
                matricules[(nom, prenom)] = mat
                matricules[f"{nom} {prenom}"] = mat
                matricules[f"{nom}_{prenom}"] = mat
    return matricules


def soundex_like(s1, s2):
    """Check if two strings are similar based on consonant patterns"""
    if not s1 or not s2:
        return False
    vowels = 'aeiouy'
    s1_cons = ''.join(c for c in s1 if c not in vowels)
    s2_cons = ''.join(c for c in s2 if c not in vowels)
    return s1_cons[:4] == s2_cons[:4] or s1_cons[:3] == s2_cons[:3]


def find_matricule(nom_raw, prenom_raw, matricules):
    """Find the MAT code corresponding to an employee using multiple matching strategies"""
    nom = normalize_text(nom_raw)
    prenom = normalize_text(prenom_raw) if prenom_raw else ""
    combined = f"{nom} {prenom}".strip() if prenom else nom

    # Method 1: Exact (nom, prenom) tuple match
    if prenom and (nom, prenom) in matricules:
        return matricules[(nom, prenom)]

    # Method 2: Combined "nom prenom" string match
    if combined and combined in matricules:
        return matricules[combined]

    # Method 3: Just nom match (if nom contains both)
    if nom and nom in matricules:
        return matricules[nom]

    # Method 4: Inverted order "prenom nom"
    inverted = f"{prenom} {nom}".strip() if prenom else nom
    if inverted and inverted in matricules:
        return matricules[inverted]

    # Method 5: Split nom if it contains space
    if not prenom and ' ' in nom:
        parts = nom.split()
        if len(parts) == 2:
            nom_split, prenom_split = parts[0], parts[1]
            if (nom_split, prenom_split) in matricules:
                return matricules[(nom_split, prenom_split)]
            if (prenom_split, nom_split) in matricules:
                return matricules[(prenom_split, nom_split)]
            combined_split = f"{nom_split} {prenom_split}"
            if combined_split in matricules:
                return matricules[combined_split]
            inverted_split = f"{prenom_split} {nom_split}"
            if inverted_split in matricules:
                return matricules[inverted_split]

    # Method 6: Iterate through all keys for fuzzy matching
    for key, mat in matricules.items():
        if isinstance(key, str):
            key_norm = normalize_text(key)
            if key_norm == combined:
                return mat
            if key_norm == inverted:
                return mat
            if key_norm.startswith(nom + ' ') and prenom and key_norm.endswith(prenom):
                return mat
            if prenom and key_norm.endswith(f" {prenom}"):
                key_parts = key_norm.split()
                if len(key_parts) >= 2:
                    key_nom_csv = ' '.join(key_parts[:-1])
                    if nom in key_nom_csv or key_nom_csv in nom:
                        return mat
        elif isinstance(key, tuple) and len(key) == 2:
            key_nom, key_prenom = normalize_text(key[0]), normalize_text(key[1])
            if key_nom == nom and key_prenom == prenom:
                return mat
            if prenom and f"{key_nom} {key_prenom}" == combined:
                return mat
            if prenom and f"{key_prenom} {key_nom}" == combined:
                return mat
            if prenom and key_prenom == prenom:
                if nom in key_nom or key_nom in nom or soundex_like(nom, key_nom):
                    return mat
            if prenom and key_prenom in prenom:
                if nom in key_nom or key_nom in nom:
                    return mat

    # Method 7: Match by prénom only if unique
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


def process_pointage(xls_bytes, csv_bytes):
    """Process Excel file and replace matricules. Returns (output_bytes, stats_dict)"""
    matricules = load_matricules(csv_bytes)

    # Open Excel file from bytes
    wb = xlrd.open_workbook(file_contents=xls_bytes, formatting_info=True)
    sh = wb.sheet_by_index(0)

    # Find column indices
    header_row = [sh.cell_value(0, col).lower().strip() for col in range(sh.ncols)]

    try:
        matricule_idx = header_row.index('matricule')
    except ValueError:
        raise ValueError("Colonne 'Matricule' non trouvée dans le fichier Excel")

    nom_idx = header_row.index('nom') if 'nom' in header_row else None
    prenom_idx = header_row.index('prénom') if 'prénom' in header_row else None
    if prenom_idx is None:
        prenom_idx = header_row.index('prenom') if 'prenom' in header_row else None

    # Copy workbook to preserve formatting
    out_wb = copy(wb)
    out_sh = out_wb.get_sheet(0)

    replacements = 0
    not_found = set()

    for row_idx in range(1, sh.nrows):
        nom_raw = sh.cell_value(row_idx, nom_idx) if nom_idx is not None else ""
        prenom_raw = sh.cell_value(row_idx, prenom_idx) if prenom_idx is not None else ""

        new_mat = find_matricule(nom_raw, prenom_raw, matricules)

        if new_mat:
            out_sh.write(row_idx, matricule_idx, new_mat)
            replacements += 1
        else:
            old_mat = sh.cell_value(row_idx, matricule_idx)
            not_found.add((str(nom_raw), str(prenom_raw), str(old_mat)))

    # Save to bytes
    output = io.BytesIO()
    out_wb.save(output)
    output.seek(0)

    stats = {
        'total': sh.nrows - 1,
        'replaced': replacements,
        'not_found_count': len(not_found),
        'not_found': sorted(not_found)[:50]  # Max 50 items
    }

    return output.getvalue(), stats


# =============================================================================
# Streamlit UI
# =============================================================================

st.set_page_config(
    page_title="Mise à jour Matricules RH",
    page_icon="🏢",
    layout="centered"
)

st.title("🏢 Mise à jour Matricules RH")
st.markdown("Remplace automatiquement les matricules par les codes MAT")

# Check for MATRICULES.csv in the repository
csv_path = os.path.join(os.path.dirname(__file__), 'MATRICULES.csv')
if os.path.exists(csv_path):
    with open(csv_path, 'rb') as f:
        csv_bytes = f.read()
    st.success("✅ Fichier MATRICULES.csv trouvé")
else:
    st.error("❌ Fichier MATRICULES.csv non trouvé dans le repository")
    st.info("Assurez-vous que MATRICULES.csv est présent dans le même dossier que streamlit_app.py")
    csv_bytes = None

# File uploader
uploaded_file = st.file_uploader(
    "Upload your Excel timesheet file",
    type=['xls'],
    help="Only .xls files are supported (legacy Excel format)"
)

if uploaded_file is not None:
    # Display file info
    st.write(f"**📄 File:** {uploaded_file.name}")
    st.write(f"**Size:** {uploaded_file.size / 1024:.2f} KB")

    # Process button
    if st.button("🚀 Traiter le fichier", type="primary"):
        if csv_bytes is None:
            st.error("Please upload MATRICULES.csv to the repository first")
        else:
            try:
                with st.spinner("⏳ Traitement en cours..."):
                    # Read uploaded file bytes
                    xls_bytes = uploaded_file.read()

                    # Process the file
                    output_bytes, stats = process_pointage(xls_bytes, csv_bytes)

                    # Display results
                    st.success(f"✅ Fichier traité avec succès! **{stats['replaced']}** matricules remplacés.")

                    # Show statistics
                    st.subheader("📊 Résultats du traitement")
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        st.metric("Lignes traitées", stats['total'])
                    with col2:
                        st.metric("Matricules remplacés", stats['replaced'])
                    with col3:
                        st.metric("Non trouvés", stats['not_found_count'])

                    # Show not found employees if any
                    if stats['not_found_count'] > 0:
                        with st.expander(f"🔍 Voir la liste des employés non trouvés ({stats['not_found_count']})"):
                            for nom, prenom, old_mat in stats['not_found']:
                                st.write(f"**{nom}** {prenom} (mat: {old_mat})")

                    # Download button
                    timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                    download_filename = f"Pointage_Mat_Update_{timestamp}.xls"

                    st.download_button(
                        label="📥 Télécharger le fichier traité",
                        data=output_bytes,
                        file_name=download_filename,
                        mime="application/vnd.ms-excel",
                        type="primary"
                    )

            except Exception as e:
                st.error(f"❌ Erreur lors du traitement: {str(e)}")

# Footer
st.markdown("---")
st.caption("Application RH - Mise à jour des matricules | Déployé sur Streamlit Cloud")
