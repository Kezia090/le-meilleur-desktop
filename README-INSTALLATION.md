# 🏪 LE MEILLEUR — Application Desktop Windows
## Guide d'installation complet

---

## 📋 Ce dont vous avez besoin

1. **Node.js** → https://nodejs.org (version LTS)
2. **Git** → https://git-scm.com
3. **Un compte GitHub** (vous en avez déjà un ✅)

---

## 🚀 ÉTAPE 1 — Créer le projet sur votre PC

Ouvrez le terminal (cmd ou PowerShell) et tapez :

```bash
# Créer le dossier du projet
mkdir le-meilleur-desktop
cd le-meilleur-desktop

# Initialiser le projet Node
npm init -y

# Installer Electron + React + les outils nécessaires
npm install electron
npm install react react-dom
npm install --save-dev electron-builder vite @vitejs/plugin-react concurrently wait-on
```

---

## 📁 ÉTAPE 2 — Structure des fichiers

Votre dossier doit ressembler à ceci :

```
le-meilleur-desktop/
├── electron/
│   └── main.js          ← Fichier principal Electron (fourni)
├── src/
│   ├── App.jsx          ← L'application React (fourni)
│   └── main.jsx         ← Point d'entrée React (fourni)
├── index.html           ← Page HTML (fourni)
├── vite.config.js       ← Config Vite (fourni)
├── package.json         ← Config du projet (fourni)
└── electron-builder.yml ← Config pour créer le .exe (fourni)
```

---

## ⚡ ÉTAPE 3 — Lancer en mode développement

```bash
npm run dev
```
→ L'application s'ouvre comme une vraie fenêtre Windows !

---

## 📦 ÉTAPE 4 — Créer le fichier .exe installable

```bash
npm run build
```
→ Un fichier **LeMeilleur-Setup.exe** sera créé dans le dossier `dist/`
→ Vous pouvez l'installer sur n'importe quel PC Windows !

---

## 🔄 Mettre à jour l'application

```bash
git add .
git commit -m "mise a jour"
git push
npm run build
```

