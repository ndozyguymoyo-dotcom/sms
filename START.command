#!/bin/bash
# Fourzero Digital — Mac Launcher (v5.3 — with DB migration)

cd "$(dirname "$0")"

clear
echo ""
echo "  ================================================"
echo "    FOURZERO DIGITAL — Agency Command Centre"
echo "  ================================================"
echo ""

# ── AUTO-MIGRATE DATA from old installs ──────────────────
# If this folder has no fourzero.db but an old install exists nearby, offer to copy it.
if [ ! -f "./fourzero.db" ]; then
    # Look for existing DBs in common spots — other fz folders in parent dir, Desktop, Documents, Downloads
    CANDIDATES=()
    while IFS= read -r db; do
        # Skip the current folder
        if [ "$db" != "./fourzero.db" ]; then
            CANDIDATES+=("$db")
        fi
    done < <(find "$HOME/Desktop" "$HOME/Documents" "$HOME/Downloads" -maxdepth 4 -name "fourzero.db" -type f 2>/dev/null | head -5)

    if [ ${#CANDIDATES[@]} -gt 0 ]; then
        echo "  📂 Found existing Fourzero data from previous install(s):"
        echo ""
        i=1
        for db in "${CANDIDATES[@]}"; do
            size=$(stat -f%z "$db" 2>/dev/null || echo "?")
            mod=$(stat -f "%Sm" -t "%Y-%m-%d %H:%M" "$db" 2>/dev/null || echo "?")
            echo "    [$i] $db"
            echo "        ($(($size / 1024))KB, last modified $mod)"
            i=$((i+1))
        done
        echo "    [n] Start fresh — no migration"
        echo ""
        read -p "  Copy data from which install? [1-${#CANDIDATES[@]} or n]: " choice

        if [[ "$choice" =~ ^[0-9]+$ ]] && [ "$choice" -ge 1 ] && [ "$choice" -le "${#CANDIDATES[@]}" ]; then
            chosen="${CANDIDATES[$(($choice - 1))]}"
            cp "$chosen" "./fourzero.db"
            echo "  ✓ Copied $chosen → ./fourzero.db"
            echo "    Your leads, tasks, activities, and settings are migrated."
            echo ""
        else
            echo "  ✓ Starting fresh."
            echo ""
        fi
    fi
fi

# ── PYTHON CHECK ─────────────────────────────────────────
if command -v python3 &> /dev/null; then
    PYTHON=python3
    PIP=pip3
elif command -v python &> /dev/null && python --version 2>&1 | grep -q "Python 3"; then
    PYTHON=python
    PIP=pip
else
    echo "  ❌ Python 3 is not installed."
    echo ""
    echo "  Install Python 3:"
    echo "    • Download: https://www.python.org/downloads/"
    echo "    • Homebrew: brew install python"
    echo ""
    read -p "  Press Enter to close..."
    exit 1
fi

echo "  ✓ Python: $($PYTHON --version)"
echo ""
echo "  Installing / checking required packages..."

$PIP install flask openpyxl python-docx pillow --quiet 2>/dev/null \
 || $PIP install --user flask openpyxl python-docx pillow --quiet 2>/dev/null \
 || $PIP install --break-system-packages flask openpyxl python-docx pillow --quiet 2>/dev/null

if ! $PYTHON -c "import flask, openpyxl, docx, PIL" 2>/dev/null; then
    echo "  ⚠ Package install failed. Trying fallback..."
    $PIP install --break-system-packages --user flask openpyxl python-docx pillow 2>&1 | tail -3
fi

if ! $PYTHON -c "import flask, openpyxl, docx, PIL" 2>/dev/null; then
    echo ""
    echo "  ❌ Could not install packages. Try manually in Terminal:"
    echo "      pip3 install --user flask openpyxl python-docx pillow"
    echo ""
    read -p "  Press Enter to close..."
    exit 1
fi

echo "  ✓ Packages ready."
echo ""

# ── DB BACKUP for safety ─────────────────────────────────
if [ -f "./fourzero.db" ]; then
    # Keep a rolling daily backup
    BACKUP_DIR="./db_backups"
    mkdir -p "$BACKUP_DIR"
    DAY=$(date +%Y-%m-%d)
    BACKUP_FILE="$BACKUP_DIR/fourzero_${DAY}.db"
    if [ ! -f "$BACKUP_FILE" ]; then
        cp "./fourzero.db" "$BACKUP_FILE"
        echo "  ✓ Daily backup saved: $BACKUP_FILE"
    fi
    # Keep only last 14 daily backups
    ls -1t "$BACKUP_DIR"/fourzero_*.db 2>/dev/null | tail -n +15 | xargs rm -f 2>/dev/null
fi

echo ""
echo "  ------------------------------------------------"
echo "    Server starting at http://localhost:5000"
echo "    Your browser will open automatically."
echo ""
echo "    From iPhone/iPad on same WiFi: http://$(ipconfig getifaddr en0 2>/dev/null || echo 'YOUR-IP'):5000"
echo ""
echo "    Press Ctrl+C to stop."
echo "  ------------------------------------------------"
echo ""

$PYTHON server.py
