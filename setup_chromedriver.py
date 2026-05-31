"""
Downloads the correct ChromeDriver for the Chrome/Chromium binary found on this machine.
Run once before using automateFastPeopleSearch.com.py.
"""
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import urllib.request
import zipfile

BIN_DIR = os.path.join(os.path.dirname(__file__), "bin")
VERSIONS_URL = (
    "https://googlechromelabs.github.io/chrome-for-testing/"
    "known-good-versions-with-downloads.json"
)

CHROME_CANDIDATES = [
    os.environ.get("CHROME_BINARY", ""),
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
    "/opt/pw-browsers/chromium",
    "/usr/bin/google-chrome",
    "/usr/bin/chromium-browser",
    "/usr/bin/chromium",
]


def detect_chrome_version():
    for binary in CHROME_CANDIDATES:
        if not binary or not os.path.exists(binary):
            continue
        try:
            out = subprocess.check_output([binary, "--version"], stderr=subprocess.DEVNULL)
            m = re.search(r"[\d]+\.[\d]+\.[\d]+\.[\d]+", out.decode())
            if m:
                return m.group(), binary
        except Exception:
            continue
    sys.exit("Could not find Chrome/Chromium. Set CHROME_BINARY env var to its path.")


def get_platform_key():
    system = platform.system()
    machine = platform.machine()
    if system == "Darwin":
        return "mac-arm64" if machine == "arm64" else "mac-x64"
    if system == "Linux":
        return "linux64"
    if system == "Windows":
        return "win64"
    sys.exit(f"Unsupported platform: {system}")


def download_chromedriver(version, platform_key):
    print(f"Fetching ChromeDriver index...")
    with urllib.request.urlopen(VERSIONS_URL) as resp:
        data = json.load(resp)

    major = version.split(".")[0]
    # Find closest matching version (same major, prefer exact match)
    candidates = [
        v for v in data["versions"]
        if v["version"].startswith(major + ".")
        and "chromedriver" in v.get("downloads", {})
    ]
    if not candidates:
        sys.exit(f"No ChromeDriver found for Chrome {major}.x")

    # Prefer exact match, fall back to latest in same major
    exact = [v for v in candidates if v["version"] == version]
    chosen = exact[0] if exact else candidates[-1]
    chosen_version = chosen["version"]

    url = next(
        d["url"]
        for d in chosen["downloads"]["chromedriver"]
        if d["platform"] == platform_key
    )

    zip_path = os.path.join(BIN_DIR, "chromedriver.zip")
    os.makedirs(BIN_DIR, exist_ok=True)

    print(f"Downloading ChromeDriver {chosen_version} for {platform_key}...")
    urllib.request.urlretrieve(url, zip_path)

    with zipfile.ZipFile(zip_path, "r") as zf:
        for name in zf.namelist():
            if os.path.basename(name) in ("chromedriver", "chromedriver.exe"):
                zf.extract(name, BIN_DIR)
                extracted = os.path.join(BIN_DIR, name)
                dest = os.path.join(BIN_DIR, os.path.basename(name))
                shutil.move(extracted, dest)
                os.chmod(dest, 0o755)
                break

    os.remove(zip_path)
    # Remove leftover subdirectories from zip
    for entry in os.listdir(BIN_DIR):
        full = os.path.join(BIN_DIR, entry)
        if os.path.isdir(full):
            shutil.rmtree(full)

    driver_name = "chromedriver.exe" if platform.system() == "Windows" else "chromedriver"
    driver_path = os.path.join(BIN_DIR, driver_name)
    print(f"ChromeDriver ready: {driver_path}")
    return driver_path


def main():
    version, binary = detect_chrome_version()
    print(f"Detected Chrome {version} at {binary}")
    platform_key = get_platform_key()
    download_chromedriver(version, platform_key)
    print("Setup complete. You can now run: python automateFastPeopleSearch.com.py")


if __name__ == "__main__":
    main()
