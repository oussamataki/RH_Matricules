# Application RH - Mise à jour des Matricules

Cette application web permet de remplacer automatiquement les matricules dans les fichiers de pointage Excel par les codes MAT du fichier de référence CSV.

## 📋 Prérequis

- Python 3.6 ou supérieur
- Les fichiers suivants doivent être présents dans le même dossier :
  - `app.py` (l'application)
  - `MATRICULES.csv` (fichier de référence des matricules)

## 🚀 Installation sur un nouveau PC

### Étape 1 : Installer Python

Si Python n'est pas installé :
1. Téléchargez Python depuis https://www.python.org/downloads/
2. Installez Python en cochant **"Add Python to PATH"**

### Étape 2 : Installer les dépendances

Ouvrez une invite de commande (cmd) dans le dossier de l'application et exécutez :

```bash
pip install flask xlrd xlutils xlwt
```

Ou utilisez le fichier d'installation inclus :

```bash
install_requirements.bat
```

### Étape 3 : Lancer l'application

**Option 1 - Utiliser le fichier batch (recommandé) :**
```
Double-cliquez sur start_app.bat
```

**Option 2 - En ligne de commande :**
```bash
python app.py
```

### Étape 4 : Accéder à l'application

Ouvrez votre navigateur web et allez à l'adresse :
```
http://localhost:5000
```

## 📖 Comment utiliser l'application

1. **Ouvrez l'application** dans votre navigateur (http://localhost:5000)

2. **Uploadez votre fichier Excel** de pointage :
   - Glissez-déposez le fichier dans la zone prévue
   - Ou cliquez pour sélectionner le fichier

3. **Cliquez sur "Traiter le fichier"**

4. **Téléchargez le fichier traité** :
   - Le téléchargement démarre automatiquement
   - Le fichier de sortie conserve le même formatage que l'original
   - Seule la colonne "Matricule" est modifiée

## 🔧 Fonctionnement

L'application :
- Lit le fichier Excel de pointage uploadé
- Compare les noms et prénoms avec le fichier `MATRICULES.csv`
- Remplace la colonne "Matricule" par le code "MAT" correspondant
- Conserve tous les employés non trouvés avec leur ancien matricule
- Génère un rapport détaillé après traitement

## 📁 Fichiers requis

| Fichier | Description |
|---------|-------------|
| `app.py` | Application web Flask |
| `MATRICULES.csv` | Fichier de référence (MAT, NOMS, PRENOMS) |
| `start_app.bat` | Script de démarrage rapide |
| `install_requirements.bat` | Script d'installation des dépendances |

## 🌐 Accès depuis un autre PC sur le réseau

Pour rendre l'application accessible depuis d'autres PC sur le réseau local :

1. Modifiez la ligne dans `app.py` :
   ```python
   app.run(debug=False, host='0.0.0.0', port=5000)
   ```

2. Trouvez l'adresse IP de votre PC (commande : `ipconfig`)

3. Les autres utilisateurs peuvent accéder à :
   ```
   http://<VOTRE_IP>:5000
   ```

## 🛠️ Dépannage

### Le serveur ne démarre pas
- Vérifiez que Python est installé
- Vérifiez que les dépendances sont installées (`pip list`)

### Erreur "Port already in use"
- Un autre programme utilise le port 5000
- Modifiez le port dans `app.py` : `app.run(..., port=5001)`

### Le fichier CSV n'est pas trouvé
- Assurez-vous que `MATRICULES.csv` est dans le même dossier que `app.py`

## 📊 Statistiques

Après chaque traitement, l'application affiche :
- Nombre total de lignes traitées
- Nombre de matricules remplacés
- Nombre d'employés non trouvés
- Liste détaillée des employés non trouvés

---

**Développé pour le service RH** 🏢
