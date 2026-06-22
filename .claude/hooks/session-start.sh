#!/bin/bash
set -euo pipefail

if [ "${CLAUDE_CODE_REMOTE:-}" != "true" ]; then
  exit 0
fi

# Upgrade setuptools (older system version blocks some packages from building)
pip install --upgrade setuptools

# Install project dependencies available in headless environment
pip install pandas openpyxl

# Install linter for code quality checks
pip install flake8

# Note: pywhatkit requires pyautogui -> mouseinfo -> tkinter + X11 display.
# These GUI automation deps are not available in the remote headless environment.
# pywhatkit works normally when running locally on a machine with a browser and display.
