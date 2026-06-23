# 🏪 LE MEILLEUR — Guide d'installation complet
## Application Desktop Windows — 6 étapes

---

## ✅ ÉTAPE 1 — Installer Node.js sur votre PC

1. Allez sur **https://nodejs.org**
2. Téléchargez la version **LTS** (bouton vert)
3. Installez-le (cliquez "Next" jusqu'à la fin)
4. Vérifiez l'installation : ouvrez le terminal et tapez :
   ```
   node --version
   npm --version
   ```
   Vous devez voir des numéros de version s'afficher.

---

## ✅ ÉTAPE 2 — Installer Git sur votre PC

1. Allez sur **https://git-scm.com/downloads**
2. Cliquez **Download for Windows**
3. Installez-le (laissez toutes les options par défaut)
4. Vérifiez :
   ```
   git --version
   ```

---

## ✅ ÉTAPE 3 — Mettre le projet sur GitHub

1. Allez sur **https://github.com** et connectez-vous
2. Cliquez **"New repository"** (bouton vert)
3. Nommez-le : `le-meilleur-desktop`
4. Laissez **Public**, ne cochez rien d'autre
5. Cliquez **"Create repository"**
6. Sur la page créée, cliquez **"uploading an existing file"**
7. Glissez-déposez TOUS les fichiers de ce dossier (y compris les sous-dossiers `src/` et `electron/`)
8. Cliquez **"Commit changes"**

---

## ✅ ÉTAPE 4 — Ouvrir le projet sur votre PC

1. Créez un dossier sur votre Bureau : `le-meilleur-desktop`
2. Copiez tous les fichiers de ce dossier dedans
3. Ouvrez le **terminal** dans ce dossier :
   - Clic droit dans le dossier → **"Ouvrir dans le terminal"**
   - Ou : tapez `cmd` dans la barre d'adresse de l'explorateur
4. Tapez cette commande pour installer les dépendances :
   ```
   npm install
   ```
   ⏳ Attendez 2-3 minutes que tout s'installe.

---

## ✅ ÉTAPE 5 — Tester l'application (mode développement)

Dans le terminal, tapez :
```
npm run dev
```

🎉 L'application s'ouvre comme une vraie fenêtre Windows !

**Comptes de test :**
| Poste | PIN |
|-------|-----|
| Réceptionniste | 1111 |
| Caissier | 2222 |
| Magasinier | 3333 |
| Administrateur | 1234 |

Pour quitter : fermez la fenêtre ou tapez `Ctrl+C` dans le terminal.

---

## ✅ ÉTAPE 6 — Créer le fichier .exe installable

Quand vous êtes prêt à installer l'app définitivement sur le PC du magasin :

```
npm run build
```

⏳ Attendez 5-10 minutes...

📦 Un fichier **`LeMeilleur-Setup.exe`** sera créé dans le dossier **`dist-exe/`**

Double-cliquez dessus pour l'installer sur n'importe quel PC Windows !
L'application apparaîtra dans le menu Démarrer et sur le Bureau.

---

## 🔄 Mettre à jour l'application plus tard

Chaque fois que vous modifiez le code :
```
git add .
git commit -m "description de la modification"
git push
npm run build
```

---

## ❓ Problèmes fréquents

**"npm n'est pas reconnu"** → Redémarrez le PC après avoir installé Node.js

**"La fenêtre ne s'ouvre pas"** → Vérifiez que le port 5173 n'est pas bloqué

**"Erreur lors du build"** → Tapez `npm install` d'abord, puis `npm run build`

---

## 📞 Structure des fichiers

```
le-meilleur-desktop/
├── electron/
│   └── main.js          ← Fenêtre Windows (Electron)
├── src/
│   ├── App.jsx          ← Toute l'application
│   └── main.jsx         ← Point d'entrée React
├── index.html           ← Page principale
├── vite.config.js       ← Configuration build
├── package.json         ← Dépendances et scripts
├── .gitignore           ← Fichiers à ignorer sur GitHub
├── GUIDE-ETAPES.md      ← Ce guide
└── README-INSTALLATION.md ← Guide détaillé
```
