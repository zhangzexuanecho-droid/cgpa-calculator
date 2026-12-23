#!/bin/bash
# CGPA Calculator V3.0 - double-click launcher for macOS.

cd "$(dirname "$0")" || exit 1

# Try the interpreters already present on this machine. Use the first one
# that has tkinter and a Tk version new enough to actually draw a window.
candidates=("$HOME/.local/bin/python3.15" "python3.15" "$HOME/.local/bin/python3" "python3" "/usr/bin/python3")

for py in "${candidates[@]}"; do
    if command -v "$py" >/dev/null 2>&1 && \
       "$py" -c "import tkinter, sys; sys.exit(0 if tkinter.TkVersion >= 8.6 else 1)" >/dev/null 2>&1; then
        exec "$py" cgpa_app.py
    fi
done

echo "CGPA Calculator could not start: no Python 3 with Tk 8.6+ was found."
echo "This Mac can use: ~/.local/bin/python3.15 cgpa_app.py"
echo "Or install Python 3 from https://www.python.org/downloads/ and try again."
read -r -p "Press Enter to close..."
