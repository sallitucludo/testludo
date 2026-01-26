# ComparAsso

Plateforme de suivi et benchmark des collectes pour associations.

## Installation

1. Ouvrir un terminal dans ce dossier
2. Installer les dépendances :
```bash
npm install
```

3. Lancer le serveur de développement :
```bash
npm run dev
```

4. Ouvrir http://localhost:3000 dans votre navigateur

## Build pour production

```bash
npm run build
```

Les fichiers seront générés dans le dossier `dist/`

## Déploiement

### Vercel (recommandé)
1. Créer un compte sur vercel.com
2. Connecter votre repo GitHub
3. Déployer automatiquement

### Netlify
1. Créer un compte sur netlify.com
2. Drag & drop le dossier `dist/` après le build

## Structure du projet

```
comparasso/
├── src/
│   ├── App.jsx         # Composant principal
│   ├── main.jsx        # Point d'entrée
│   ├── firebase.js     # Configuration Firebase
│   └── styles/
│       └── index.css   # Styles globaux
├── index.html
├── package.json
└── vite.config.js
```
