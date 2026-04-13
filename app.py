#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Application web pour remplacer les matricules dans les fichiers de pointage Excel.
Interface Flask simple pour upload/download de fichiers.
"""

import os
import csv
import datetime
import xlrd
from xlutils.copy import copy
from flask import Flask, request, send_file, render_template_string, flash, redirect, url_for

app = Flask(__name__)
app.secret_key = 'rh-matricule-secret-key-2026'

# Dossier pour les fichiers temporaires
UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp_uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # Max 16MB


def normalize_text(text):
    """Normalise un texte : minuscules, sans accents, espaces/séparateurs simplifiés"""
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


def load_matricules(csv_path):
    """Charge le fichier CSV MATRICULES.csv"""
    matricules = {}
    with open(csv_path, 'r', encoding='utf-8') as f:
        reader = csv.reader(f, delimiter=',')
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
    """Vérifie si deux chaînes sont similaires"""
    if not s1 or not s2:
        return False
    vowels = 'aeiouy'
    s1_cons = ''.join(c for c in s1 if c not in vowels)
    s2_cons = ''.join(c for c in s2 if c not in vowels)
    return s1_cons[:4] == s2_cons[:4] or s1_cons[:3] == s2_cons[:3]


def find_matricule(nom_raw, prenom_raw, matricules):
    """Trouve le MAT correspondant à un employé donné"""
    nom = normalize_text(nom_raw)
    prenom = normalize_text(prenom_raw) if prenom_raw else ""
    combined = f"{nom} {prenom}".strip() if prenom else nom

    if prenom and (nom, prenom) in matricules:
        return matricules[(nom, prenom)]

    if combined and combined in matricules:
        return matricules[combined]

    if nom and nom in matricules:
        return matricules[nom]

    inverted = f"{prenom} {nom}".strip() if prenom else nom
    if inverted and inverted in matricules:
        return matricules[inverted]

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


def process_pointage(xls_path, csv_path, output_path):
    """Traite le fichier Excel et remplace les matricules"""
    matricules = load_matricules(csv_path)

    wb = xlrd.open_workbook(xls_path, formatting_info=True)
    sh = wb.sheet_by_index(0)

    header_row = [sh.cell_value(0, col).lower().strip() for col in range(sh.ncols)]

    try:
        matricule_idx = header_row.index('matricule')
    except ValueError:
        raise ValueError("Colonne 'Matricule' non trouvée dans le fichier Excel")

    nom_idx = header_row.index('nom') if 'nom' in header_row else None
    prenom_idx = header_row.index('prénom') if 'prénom' in header_row else None
    if prenom_idx is None:
        prenom_idx = header_row.index('prenom') if 'prenom' in header_row else None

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

    out_wb.save(output_path)

    return replacements, len(not_found), not_found


HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Mise à jour Matricules - RH</title>
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            display: flex;
            justify-content: center;
            align-items: center;
            padding: 20px;
        }
        .container {
            background: white;
            border-radius: 20px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            padding: 40px;
            max-width: 600px;
            width: 100%;
        }
        h1 {
            color: #333;
            text-align: center;
            margin-bottom: 10px;
            font-size: 28px;
        }
        .subtitle {
            text-align: center;
            color: #666;
            margin-bottom: 30px;
            font-size: 14px;
        }
        .upload-area {
            border: 3px dashed #667eea;
            border-radius: 15px;
            padding: 40px 20px;
            text-align: center;
            background: #f8f9ff;
            transition: all 0.3s ease;
            cursor: pointer;
        }
        .upload-area:hover {
            border-color: #764ba2;
            background: #f0f2ff;
        }
        .upload-area.dragover {
            border-color: #764ba2;
            background: #e8ebff;
        }
        .upload-icon {
            font-size: 48px;
            margin-bottom: 15px;
        }
        .upload-text {
            color: #555;
            font-size: 16px;
            margin-bottom: 10px;
        }
        .upload-hint {
            color: #888;
            font-size: 13px;
        }
        #fileInput { display: none; }
        .file-info {
            margin-top: 20px;
            padding: 15px;
            background: #e8f5e9;
            border-radius: 10px;
            display: none;
        }
        .file-info.show { display: block; }
        .file-name {
            color: #2e7d32;
            font-weight: bold;
            margin-bottom: 5px;
        }
        .file-size { color: #666; font-size: 13px; }
        .btn {
            width: 100%;
            padding: 15px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 10px;
            font-size: 18px;
            font-weight: bold;
            cursor: pointer;
            margin-top: 20px;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }
        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
        }
        .btn:disabled {
            background: #ccc;
            cursor: not-allowed;
            transform: none;
            box-shadow: none;
        }
        .flash-messages {
            margin-bottom: 20px;
        }
        .flash {
            padding: 15px;
            border-radius: 10px;
            margin-bottom: 10px;
        }
        .flash.error { background: #ffebee; color: #c62828; }
        .flash.success { background: #e8f5e9; color: #2e7d32; }
        .flash.info { background: #e3f2fd; color: #1565c0; }
        .stats {
            margin-top: 20px;
            padding: 20px;
            background: #f5f5f5;
            border-radius: 10px;
        }
        .stats h3 {
            color: #333;
            margin-bottom: 10px;
        }
        .stat-row {
            display: flex;
            justify-content: space-between;
            padding: 8px 0;
            border-bottom: 1px solid #ddd;
        }
        .stat-row:last-child { border-bottom: none; }
        .stat-label { color: #666; }
        .stat-value { font-weight: bold; color: #333; }
        .stat-value.success { color: #2e7d32; }
        .stat-value.warning { color: #f57c00; }
        .not-found-list {
            max-height: 200px;
            overflow-y: auto;
            font-size: 12px;
            background: white;
            border-radius: 5px;
            padding: 10px;
            margin-top: 10px;
        }
        .not-found-item {
            padding: 5px 0;
            border-bottom: 1px solid #eee;
        }
        .footer {
            text-align: center;
            margin-top: 20px;
            color: #888;
            font-size: 12px;
        }
        .spinner {
            display: none;
            border: 4px solid #f3f3f3;
            border-top: 4px solid #667eea;
            border-radius: 50%;
            width: 40px;
            height: 40px;
            animation: spin 1s linear infinite;
            margin: 20px auto;
        }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>🏢 Mise à jour Matricules RH</h1>
        <p class="subtitle">Remplace automatiquement les matricules par les codes MAT</p>

        <div class="flash-messages">
            {% with messages = get_flashed_messages(with_categories=true) %}
                {% if messages %}
                    {% for category, message in messages %}
                        <div class="flash {{ category }}">{{ message }}</div>
                    {% endfor %}
                {% endif %}
            {% endwith %}
        </div>

        <form method="POST" enctype="multipart/form-data" id="uploadForm">
            <div class="upload-area" id="uploadArea">
                <div class="upload-icon">📁</div>
                <div class="upload-text">Glissez-déposez votre fichier Excel ici</div>
                <div class="upload-hint">ou cliquez pour sélectionner (.xls uniquement)</div>
                <input type="file" name="file" id="fileInput" accept=".xls">
            </div>

            <div class="file-info" id="fileInfo">
                <div class="file-name" id="fileName"></div>
                <div class="file-size" id="fileSize"></div>
            </div>

            <button type="submit" class="btn" id="submitBtn" disabled>
                🚀 Traiter le fichier
            </button>
        </form>

        <div class="spinner" id="spinner"></div>

        {% if stats %}
        <div class="stats">
            <h3>📊 Résultats du traitement</h3>
            <div class="stat-row">
                <span class="stat-label">Lignes traitées :</span>
                <span class="stat-value">{{ stats.total }}</span>
            </div>
            <div class="stat-row">
                <span class="stat-label">Matricules remplacés :</span>
                <span class="stat-value success">{{ stats.replaced }}</span>
            </div>
            <div class="stat-row">
                <span class="stat-label">Employés non trouvés :</span>
                <span class="stat-value warning">{{ stats.not_found_count }}</span>
            </div>

            {% if stats.not_found and stats.not_found_count > 0 %}
            <details>
                <summary style="cursor: pointer; margin-top: 10px; color: #f57c00;">
                    Voir la liste des employés non trouvés
                </summary>
                <div class="not-found-list">
                    {% for item in stats.not_found %}
                    <div class="not-found-item">
                        <strong>{{ item[0] }}</strong> {{ item[1] }} (mat: {{ item[2] }})
                    </div>
                    {% endfor %}
                </div>
            </details>
            {% endif %}
        </div>
        {% endif %}

        <div class="footer">
            Application RH - Mise à jour des matricules
        </div>
    </div>

    <script>
        const uploadArea = document.getElementById('uploadArea');
        const fileInput = document.getElementById('fileInput');
        const fileInfo = document.getElementById('fileInfo');
        const fileName = document.getElementById('fileName');
        const fileSize = document.getElementById('fileSize');
        const submitBtn = document.getElementById('submitBtn');
        const spinner = document.getElementById('spinner');
        const form = document.getElementById('uploadForm');

        uploadArea.addEventListener('click', () => fileInput.click());

        uploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            uploadArea.classList.add('dragover');
        });

        uploadArea.addEventListener('dragleave', () => {
            uploadArea.classList.remove('dragover');
        });

        uploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            uploadArea.classList.remove('dragover');
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                fileInput.files = files;
                handleFileSelect();
            }
        });

        fileInput.addEventListener('change', handleFileSelect);

        function handleFileSelect() {
            const file = fileInput.files[0];
            if (file) {
                if (!file.name.endsWith('.xls')) {
                    alert('Seuls les fichiers .xls sont acceptés');
                    fileInput.value = '';
                    return;
                }
                fileName.textContent = '📄 ' + file.name;
                fileSize.textContent = 'Taille: ' + (file.size / 1024).toFixed(2) + ' KB';
                fileInfo.classList.add('show');
                submitBtn.disabled = false;
            }
        }

        form.addEventListener('submit', () => {
            spinner.style.display = 'block';
            submitBtn.disabled = true;
            submitBtn.textContent = '⏳ Traitement en cours...';
        });
    </script>
</body>
</html>
"""


@app.route('/', methods=['GET', 'POST'])
def index():
    stats = None

    if request.method == 'POST':
        if 'file' not in request.files:
            flash('Aucun fichier sélectionné', 'error')
            return redirect(request.url)

        file = request.files['file']

        if file.filename == '':
            flash('Aucun fichier sélectionné', 'error')
            return redirect(request.url)

        if not file.filename.lower().endswith('.xls'):
            flash('Seuls les fichiers .xls sont acceptés', 'error')
            return redirect(request.url)

        # Sauvegarder le fichier uploadé
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"upload_{timestamp}.xls"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        # Chemin vers le fichier CSV de référence
        csv_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'MATRICULES.csv')

        if not os.path.exists(csv_path):
            flash('Fichier MATRICULES.csv non trouvé!', 'error')
            return redirect(request.url)

        # Fichier de sortie
        output_filename = f"Pointage_Mat_Update_{timestamp}.xls"
        output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)

        try:
            # Traiter le fichier
            replacements, not_found_count, not_found_set = process_pointage(filepath, csv_path, output_path)

            stats = {
                'total': replacements + not_found_count,
                'replaced': replacements,
                'not_found_count': not_found_count,
                'not_found': sorted(not_found_set)[:50]  # Max 50 items
            }

            flash(f'Fichier traité avec succès! {replacements} matricules remplacés.', 'success')

            # Envoyer le fichier en téléchargement
            return send_file(
                output_path,
                as_attachment=True,
                download_name=output_filename,
                mimetype='application/vnd.ms-excel'
            )

        except Exception as e:
            flash(f'Erreur lors du traitement: {str(e)}', 'error')
            return redirect(request.url)
        finally:
            # Nettoyer le fichier uploadé (garder le output pour download)
            if os.path.exists(filepath):
                os.remove(filepath)

    return render_template_string(HTML_TEMPLATE, stats=stats)


@app.route('/health')
def health():
    return {'status': 'ok', 'message': 'Service RH Matricule is running'}


if __name__ == '__main__':
    print("=" * 50)
    print("🏢 Application RH - Mise à jour Matricules")
    print("=" * 50)
    print()
    print("Lancement du serveur web...")
    print()
    print("Accédez à l'application via:")
    print("  👉 http://localhost:5000")
    print()
    print("Appuyez sur Ctrl+C pour arrêter le serveur")
    print("=" * 50)

    app.run(debug=False, host='0.0.0.0', port=5000)
