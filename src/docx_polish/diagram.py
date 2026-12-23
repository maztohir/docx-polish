"""Draw a Mermaid diagram as a PNG, with the official Mermaid command line tool (needs Node.js)."""
import os
import shutil
import subprocess
from pathlib import Path

MERMAID = "@mermaid-js/mermaid-cli@11"
CHROME = ["/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
          r"C:\Program Files\Google\Chrome\Application\chrome.exe"]


def find_chrome():
    found = [c for c in CHROME if Path(c).exists()]
    found += [p for p in map(shutil.which, ("google-chrome", "chromium", "chromium-browser")) if p]
    return found[0] if found else None


def draw(src, out):
    npx = shutil.which("npx")
    if not npx:
        raise RuntimeError("diagram needs Node.js: https://nodejs.org")
    env = dict(os.environ)
    chrome = env.get("PUPPETEER_EXECUTABLE_PATH") or find_chrome()
    if chrome:  # use the browser that is here, do not download another one
        env.update(PUPPETEER_EXECUTABLE_PATH=chrome, PUPPETEER_SKIP_DOWNLOAD="1")
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    r = subprocess.run([npx, "-y", MERMAID, "-i", str(src), "-o", str(out), "-b", "white", "-s", "3"],
                       capture_output=True, text=True, env=env)
    if r.returncode or not Path(out).exists():
        raise RuntimeError("Mermaid could not draw this:\n" + (r.stderr or r.stdout).strip()[-1500:])

