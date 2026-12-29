#!/bin/bash
# Установка «Учёт техники, ГСМ и путевых листов» на этот компьютер (Linux).
set -euo pipefail

SRC="$(cd "$(dirname "$0")" && pwd)"
DEST="${HOME}/.local/share/uchet-at"
BIN_DIR="${HOME}/.local/bin"
APP_DIR="${HOME}/.local/share/applications"
DESKTOP_FILE="${APP_DIR}/uchet-at.desktop"

mkdir -p "$DEST" "$BIN_DIR" "$APP_DIR" "${HOME}/Desktop" "${HOME}/.local/share/icons"

python3 - "$SRC" "$DEST" << 'PY'
import shutil
import sys
from pathlib import Path

src = Path(sys.argv[1])
dest = Path(sys.argv[2])
skip_dirs = {".git", ".venv", "__pycache__", "tests", ".pytest_cache", "build", "dist"}
skip_files = {"fleet.db", "settings.json"}

def ignore(folder, names):
    ignored = []
    for name in names:
        if name in skip_dirs or name.endswith(".pyc") or name == ".gitignore":
            ignored.append(name)
    if Path(folder).name == "data":
        ignored.extend(name for name in names if name in skip_files)
    return ignored

shutil.copytree(src, dest, ignore=ignore, dirs_exist_ok=True)
PY

if [[ ! -x "${DEST}/.venv/bin/python" ]]; then
  python3 -m venv "${DEST}/.venv"
fi
"${DEST}/.venv/bin/python" -m pip install --upgrade pip
"${DEST}/.venv/bin/pip" install -r "${DEST}/requirements.txt"

# Иконка окна и ярлыка.
QT_QPA_PLATFORM=offscreen "${DEST}/.venv/bin/python" - << PY
import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QFont, QGuiApplication, QPainter, QPixmap
app = QGuiApplication([])
pix = QPixmap(128, 128)
pix.fill(Qt.transparent)
painter = QPainter(pix)
painter.setRenderHint(QPainter.Antialiasing)
painter.setBrush(QColor("#1b5e45"))
painter.setPen(Qt.NoPen)
painter.drawRoundedRect(0, 0, 128, 128, 28, 28)
painter.setPen(QColor("white"))
painter.setFont(QFont("DejaVu Sans", 64, QFont.Bold))
painter.drawText(pix.rect(), Qt.AlignCenter, "У")
painter.end()
pix.save("${DEST}/uchet.png")
pix.save("${HOME}/.local/share/icons/uchet-at.png")
PY

cat > "${DEST}/run.sh" << EOF
#!/bin/bash
cd "${DEST}"
exec "${DEST}/.venv/bin/python" "${DEST}/main.py" "\$@"
EOF
chmod +x "${DEST}/run.sh"

cat > "${BIN_DIR}/uchet-at" << EOF
#!/bin/bash
exec "${DEST}/run.sh" "\$@"
EOF
chmod +x "${BIN_DIR}/uchet-at"

cat > "${DESKTOP_FILE}" << EOF
[Desktop Entry]
Version=1.0
Type=Application
Name=Учёт техники, ГСМ и путевых листов
Comment=Учёт техники, ГСМ и путевых листов
Exec=${DEST}/run.sh
Path=${DEST}
Icon=${HOME}/.local/share/icons/uchet-at.png
Terminal=false
Categories=Office;
StartupNotify=true
EOF
chmod +x "${DESKTOP_FILE}"
cp "${DESKTOP_FILE}" "${HOME}/Desktop/Учёт техники.desktop"
chmod +x "${HOME}/Desktop/Учёт техники.desktop"

if command -v update-desktop-database >/dev/null 2>&1; then
  update-desktop-database "${APP_DIR}" >/dev/null 2>&1 || true
fi

if [[ -w /usr/local/bin ]]; then
  ln -sfn "${BIN_DIR}/uchet-at" /usr/local/bin/uchet-at
elif sudo -n true 2>/dev/null; then
  sudo ln -sfn "${BIN_DIR}/uchet-at" /usr/local/bin/uchet-at
fi

echo "Установлено: ${DEST}"
echo "Запуск: uchet-at"
echo "Ярлык: ${HOME}/Desktop/Учёт техники.desktop"
