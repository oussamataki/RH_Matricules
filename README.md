# Application RH - Mise à jour des Matricules

Cette application web permet de remplacer automatiquement les matricules dans les fichiers de pointage Excel par les codes MAT du fichier de référence CSV.

## 🌐 Utiliser l'application en ligne (Recommandé)

Accédez directement à l'application déployée sur Streamlit Cloud :

👉 **[https://rh-matricules.streamlit.app](https://rh-matricules.streamlit.app)**

Aucune installation requise - ouvrez simplement le lien dans votre navigateur et uploadez votre fichier Excel.

---

## 💻 Installation locale (Streamlit)

### Prérequis

- Python 3.8 ou supérieur

### Étape 1 : Installer les dépendances

```bash
pip install -r requirements.txt
```

### Étape 2 : Lancer l'application

```bash
streamlit run streamlit_app.py
```

### Étape 3 : Accéder à l'application

Ouvrez votre navigateur à l'adresse affichée (généralement `http://localhost:8501`)

---

## 📖 Comment utiliser l'application

1. **Uploadez votre fichier Excel** de pointage :
   - Glissez-déposez le fichier dans la zone prévue
   - Ou cliquez pour sélectionner le fichier (.xls uniquement)

2. **Cliquez sur "Traiter le fichier"**

3. **Téléchargez le fichier traité** :
   - Le fichier de sortie conserve le même formatage que l'original
   - Seule la colonne "Matricule" est modifiée

---

## 🔧 Fonctionnement

L'application :
- Lit le fichier Excel de pointage uploadé
- Compare les noms et prénoms avec le fichier `MATRICULES.csv`
- Remplace la colonne "Matricule" par le code "MAT" correspondant
- Utilise un algorithme de correspondance fuzzy (normalisation, variations de nom, ordre inversé)
- Conserve tous les employés non trouvés avec leur ancien matricule
- Génère un rapport détaillé après traitement

---

## 📁 Structure des fichiers

| Fichier | Description |
|---------|-------------|
| `streamlit_app.py` | Application principale (Streamlit) |
| `MATRICULES.csv` | Fichier de référence (MAT, NOMS, PRENOMS) |
| `requirements.txt` | Dépendances Python |
| `.streamlit/config.toml` | Configuration Streamlit |

### Ancienne version Flask (non maintenue)

Les fichiers `app.py`, `install_requirements.bat`, et `start_app.bat` sont conservés pour référence mais ne sont plus activement maintenus.

---

## 📊 Statistiques

Après chaque traitement, l'application affiche :
- Nombre total de lignes traitées
- Nombre de matricules remplacés
- Nombre d'employés non trouvés
- Liste détaillée des employés non trouvés

---

## 🛠️ Dépannage

### Erreur "Colonne Matricule non trouvée"
- Vérifiez que votre fichier Excel contient une colonne nommée "Matricule" (première ligne)

### Erreur "MATRICULES.csv non trouvé"
- Assurez-vous que `MATRICULES.csv` est présent dans le même dossier que `streamlit_app.py`

### Le fichier ne se télécharge pas
- Vérifiez que le fichier est au format `.xls` (pas `.xlsx`)
- Taille maximale : 16 MB

---

**Développé pour le service RH** 🏢
