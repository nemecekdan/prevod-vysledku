#!/usr/bin/env bash
# Spuštění aplikace „Převod výsledků z Elevienu“.
# Při prvním spuštění se automaticky nainstaluje vše potřebné a přidá se
# zástupce do nabídky aplikací. Další spuštění už jen otevře okno.
set -e
DIR="$(cd "$(dirname "$(readlink -f "$0")")" && pwd)"
cd "$DIR"
LOG="$DIR/instalace.log"

zprava() {  # zobrazí zprávu v terminálu i v okně (pokud je k dispozici)
    echo "$1"
    if [ ! -t 1 ] && command -v notify-send >/dev/null; then notify-send "Převod výsledků" "$1"; fi
}

# 1) systémové balíčky (venv pro virtuální prostředí)
CHYBI=()
python3 -c "import ensurepip" 2>/dev/null || CHYBI+=(python3-venv)
if [ ${#CHYBI[@]} -gt 0 ]; then
    zprava "Instaluji systémové balíčky: ${CHYBI[*]} (bude potřeba heslo)…"
    if [ -t 0 ]; then
        sudo apt-get install -y "${CHYBI[@]}"
    else
        pkexec apt-get install -y "${CHYBI[@]}"
    fi
fi

# 2) virtuální prostředí s knihovnami (jen poprvé, nebo když se změní requirements.txt)
if [ ! -x .venv/bin/python ] || [ requirements.txt -nt .venv/.hotovo ]; then
    zprava "První spuštění: instaluji knihovny (chvíli to potrvá)…"
    python3 -m venv .venv >>"$LOG" 2>&1
    .venv/bin/pip install --upgrade pip >>"$LOG" 2>&1
    .venv/bin/pip install -r requirements.txt >>"$LOG" 2>&1 || {
        zprava "Instalace knihoven selhala, podrobnosti jsou v $LOG"; exit 1; }
    touch .venv/.hotovo
fi

# 3) zástupce v nabídce aplikací
DESKTOP="$HOME/.local/share/applications/prevod-vysledku.desktop"
if [ ! -f "$DESKTOP" ] || ! grep -q "$DIR/web/ikona.png" "$DESKTOP"; then
    mkdir -p "$(dirname "$DESKTOP")"
    cat > "$DESKTOP" <<EOF
[Desktop Entry]
Type=Application
Name=Převod výsledků z Elevienu
Comment=Vyplní výsledkovou listinu podle exportu z Elevienu
Exec="$DIR/spustit.sh"
Icon=$DIR/web/ikona.png
Terminal=false
Categories=Office;
EOF
    chmod +x "$DESKTOP"
    echo "Přidán zástupce do nabídky aplikací: „Převod výsledků z Elevienu“."
fi

# 4) spuštění aplikace (otevře se v prohlížeči jako samostatné okno)
exec .venv/bin/python web.py
