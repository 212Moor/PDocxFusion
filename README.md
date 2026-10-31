<div align="center">

<img src="docs/icon.png" width="96" alt="Logo Docx vers PDF" />

# Docx → PDF

**Convertissez vos documents Word en PDF et fusionnez-les en un clic.**
Une application de bureau Windows moderne, épurée, avec glisser-déposer.

![Windows](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D6?logo=windows&logoColor=white)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![License](https://img.shields.io/badge/licence-MIT-green)

<img src="docs/screenshot-dark.png" width="46%" alt="Thème sombre" />
<img src="docs/screenshot-light.png" width="46%" alt="Thème clair" />

</div>

---

## ✨ Fonctionnalités

- **Glisser-déposer** de fichiers ou de dossiers entiers (sous-dossiers inclus)
- **Conversion en lot** avec barre de progression et statut par fichier
- **Fusion en un seul PDF**, façon iLovePDF :
  - mélange de documents Word et de PDF existants
  - ordre modifiable avec les flèches ↑ ↓
  - nom du fichier final au choix
  - un **signet** automatique par document dans le PDF obtenu
- **Rendu fidèle** : utilise Microsoft Word s'il est installé, sinon LibreOffice
- **Aucun écrasement** : si `rapport.pdf` existe, le nouveau fichier devient `rapport (1).pdf`
- Dossier de sortie au choix, ou à côté de chaque document
- Thème **clair / sombre**
- 100 % local : vos documents ne quittent jamais votre ordinateur

**Formats d'entrée :** `.docx` `.doc` `.dotx` `.odt` `.rtf` `.pdf`

---

## 📥 Installation

### Pour les utilisateurs

1. Rendez-vous dans l'onglet [**Releases**](../../releases) du dépôt.
2. Téléchargez `DocxToPDF_Setup.exe` et lancez-le.
3. Suivez l'assistant (aucun droit administrateur n'est requis).

> **Avertissement Windows SmartScreen** : l'application n'est pas signée numériquement.
> Si Windows affiche « Windows a protégé votre ordinateur », cliquez sur
> **Informations complémentaires → Exécuter quand même**.

### Prérequis pour convertir des documents Word

Il faut **l'un des deux** moteurs suivants sur l'ordinateur :

| Moteur | Rendu | Remarque |
|---|---|---|
| **Microsoft Word** | Identique à Word | Utilisé en priorité s'il est détecté |
| **[LibreOffice](https://www.libreoffice.org/)** | Très bon | Gratuit, utilisé en solution de repli |

La **fusion de PDF existants** fonctionne sans aucun des deux.

---

## 🚀 Utilisation

### Convertir

1. Glissez vos fichiers Word dans la fenêtre (ou cliquez pour parcourir).
2. Choisissez le dossier de destination.
3. Cliquez sur **Convertir**.

### Fusionner

1. Ajoutez vos fichiers (Word et/ou PDF).
2. Activez **Fusionner en un seul PDF**.
3. Réordonnez les fichiers avec ↑ ↓, puis saisissez le nom du PDF final.
4. Cliquez sur **Fusionner**.

Les documents Word sont convertis puis assemblés dans l'ordre affiché. Si un fichier
échoue (protégé par mot de passe, corrompu…), la fusion est annulée plutôt que de produire
un PDF incomplet.

---

## 🛠️ Lancer depuis les sources

```bash
git clone https://github.com/<votre-compte>/<votre-depot>.git
cd <votre-depot>

pip install -r requirements.txt
python DocxToPDF.py
```

Python 3.10 ou supérieur, avec Tk (inclus par défaut dans l'installeur Python pour Windows).
Sous macOS et Linux, l'application fonctionne avec **LibreOffice** (le moteur Word n'est
disponible que sous Windows).

---

## 📦 Construire l'installateur

Sous Windows, double-cliquez sur **`build_installer.bat`**. Le script :

1. installe les dépendances Python et [PyInstaller](https://pyinstaller.org/) ;
2. construit l'application (`dist\DocxToPDF\`) ;
3. installe [Inno Setup](https://jrsoftware.org/isinfo.php) via `winget` si nécessaire ;
4. génère **`installer_output\DocxToPDF_Setup.exe`**.

Pour modifier la version affichée, éditez `MyAppVersion` dans `installer.iss`.

---

## 🗂️ Structure du projet

```
├── DocxToPDF.py          # Application (interface + moteurs + fusion)
├── installer.iss         # Script Inno Setup de l'installateur
├── build_installer.bat   # Build complet en un clic
├── icon.ico              # Icône de l'application
├── requirements.txt      # Dépendances Python
└── docs/                 # Captures d'écran
```

## ⚙️ Comment ça marche

- **Interface :** [CustomTkinter](https://github.com/TomSchimansky/CustomTkinter) et
  [tkinterdnd2](https://github.com/Eliav2/tkinterdnd2) pour le glisser-déposer.
- **Moteur Word :** pilotage de Word en arrière-plan via COM (`pywin32`). Une instance
  privée et invisible est lancée pour le lot puis fermée : un Word déjà ouvert n'est pas
  touché. Les documents sont ouverts en lecture seule et les macros sont désactivées.
- **Moteur LibreOffice :** conversion en ligne de commande (`soffice --headless`) avec un
  profil temporaire, donc compatible avec une instance LibreOffice déjà ouverte.
- **Fusion :** [pypdf](https://pypdf.readthedocs.io/), avec création des signets.

---

## ❓ Dépannage

**« Aucun moteur de conversion trouvé »**
Installez Microsoft Word ou LibreOffice, puis relancez l'application.

**L'application utilise LibreOffice alors que j'ai Word**
Word doit être une installation de bureau classique (Microsoft 365, Office 2016 et
suivants) et `pywin32` doit être installé si vous lancez depuis les sources. La version
Word du Microsoft Store n'est pas toujours détectable.

**Un document est marqué « Échec »**
Il est probablement protégé par un mot de passe ou corrompu. Ouvrez-le dans Word pour
vérifier, ou retirez-le de la liste.

**Le glisser-déposer ne fonctionne pas**
Vérifiez que `tkinterdnd2` est installé. Le clic pour parcourir reste disponible dans tous les cas.

---

## 🤝 Contribuer

Les issues et pull requests sont les bienvenues. Idées d'évolutions : séparation de PDF,
compression, protection par mot de passe, prise en charge de Word pour Mac.

## 📄 Licence

Distribué sous licence MIT. Voir le fichier `LICENSE`.
