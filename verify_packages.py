#!/usr/bin/env python3
"""
verify_packages.py
Verifies installed Python packages in the active venv against requirements.txt
by version and logs typosquat/user-confirmable warnings.
"""

import os
import sys
import re
from datetime import datetime
import importlib.metadata
from dotenv import load_dotenv

# Load config.env
CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.env")
if os.path.exists(CONFIG_PATH):
    load_dotenv(CONFIG_PATH)
else:
    print(f"[WARNING] config.env not found at {CONFIG_PATH}, using defaults.")

LOGS_DIR = os.path.expandvars(os.getenv("LOGS_DIR", os.path.join(os.path.expanduser("~"), "Desktop", "Logs")))
REQUIREMENTS_FILE = os.path.expandvars(os.getenv("REQUIREMENTS_TXT", "requirements.txt"))

os.makedirs(LOGS_DIR, exist_ok=True)
TIMESTAMP = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
LOG_FILE = os.path.join(LOGS_DIR, f"verify_packages_{TIMESTAMP}.log")

def log(message: str):
    print(message)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(message + "\n")
    except Exception as e:
        print(f"[ERROR] Failed to write log: {e}")

def parse_requirements(file_path: str):
    reqs = {}
    with open(file_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            match = re.match(r"([^=\[\]]+)(?:\[[^\]]+\])?==([^\s\\]+)", line)
            if match:
                pkg, ver = match.groups()
                norm_pkg = pkg.lower().replace("-", "_")
                reqs[norm_pkg] = {"name": pkg, "version": ver}
    return reqs

def ensure_venv():
    if sys.prefix == getattr(sys, "base_prefix", sys.prefix):
        log("[ERROR] Not running inside a virtual environment!")
        sys.exit(1)
    else:
        log(f"[INFO] Verified running in venv: {sys.prefix}")

def get_installed_packages():
    installed = {}
    for dist in importlib.metadata.distributions():
        name = dist.metadata.get("Name")
        if name:
            norm_name = name.lower().replace("-", "_")
            installed[norm_name] = {
                "name": name,
                "version": dist.version
            }
    return installed

def main():
    log("=== Package Verification Started ===")
    log(f"Timestamp: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    ensure_venv()

    if not os.path.exists(REQUIREMENTS_FILE):
        log(f"[ERROR] {REQUIREMENTS_FILE} not found!")
        sys.exit(1)

    expected = parse_requirements(REQUIREMENTS_FILE)
    installed = get_installed_packages()
    success = True

    for norm_name, pkg_info in expected.items():
        if norm_name not in installed:
            # check for minor name variations
            match_found = False
            for installed_name in installed:
                if norm_name.replace("-", "_") == installed_name.replace("-", "_").replace(".", "_"):
                    match_found = True
                    log(f"[WARNING] Package name mismatch: expected {pkg_info['name']}=={pkg_info['version']}, "
                        f"found installed {installed[installed_name]['name']}=={installed[installed_name]['version']}")
                    log("[NOTE] Confirm this is intentional and not a typosquat/malicious package.")
                    break
            if match_found:
                continue
            else:
                log(f"[ERROR] Missing package: {pkg_info['name']}=={pkg_info['version']}")
                log("[WARNING] Please verify this package is not a typosquat or malicious package!")
                success = False
                continue

        installed_version = installed[norm_name]["version"]
        if installed_version != pkg_info["version"]:
            log(f"[ERROR] Version mismatch for {pkg_info['name']}: expected {pkg_info['version']}, found {installed_version}")
            success = False

    # Extra packages installed
    for norm_name, pkg_info in installed.items():
        if norm_name not in expected:
            log(f"[WARNING] Extra package installed: {pkg_info['name']}=={pkg_info['version']}")
            log("[NOTE] Confirm this is intentional and not a typosquat/malicious package.")

    if success:
        log("[OK] All required packages are installed with correct versions.")
    else:
        log("[FAIL] Some packages are missing or version mismatched.")

    log("=== Package Verification Complete ===")
    sys.exit(0 if success else 1)

if __name__ == "__main__":
    main()
