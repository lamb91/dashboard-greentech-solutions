#!/bin/bash
# Deploy dashboard-banche su GitHub per Netlify
# Uso: chmod +x deploy_banche.sh && ./deploy_banche.sh

set -e

# 1. Crea la cartella del progetto (se non esiste) clonando la struttura
PROJECT_DIR=~/Documents/dashboard-banche

if [ ! -d "$PROJECT_DIR" ]; then
  echo "📁 Creo la cartella del progetto..."
  mkdir -p "$PROJECT_DIR"

  # Copia la struttura dal progetto dimo esistente
  cp -r ~/Documents/dashboard-dimo/. "$PROJECT_DIR/"

  # Rimuovo il vecchio .git per inizializzare da zero
  rm -rf "$PROJECT_DIR/.git"

  cd "$PROJECT_DIR"

  # Inizializza nuovo repo git
  git init

  # Crea la repo su GitHub (richiede gh CLI autenticato)
  echo "🔗 Creo la repository su GitHub..."
  gh repo create dashboard-banche --public --source=. --remote=origin

  echo "✅ Repository creata!"
else
  echo "📁 Cartella progetto già esistente"
  cd "$PROJECT_DIR"
fi

# 2. Copia il JSX aggiornato
echo "📄 Copio App.jsx aggiornato..."
cat ~/Downloads/dimo_v8d_final_banche.jsx > src/App.jsx

# 3. Aggiorna index.html con il titolo bancario
sed -i '' 's|<title>.*</title>|<title>Report Performance Voicebot — Banca Retail</title>|' index.html

# 4. Aggiorna il nome nel package.json
sed -i '' 's|"name": ".*"|"name": "dashboard-banche"|' package.json

# 5. Git add, commit e push
echo "🚀 Push su GitHub..."
git add .
git commit -m "Dashboard voicebot banca retail - report performance"
git push --force

echo ""
echo "✅ Deploy completato!"
echo "👉 Ora importa 'dashboard-banche' su Netlify dal tuo GitHub"
