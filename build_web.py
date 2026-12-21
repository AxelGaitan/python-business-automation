"""Build the static browser edition into dist/ without copying private repo content."""
from pathlib import Path
import shutil

ROOT = Path(__file__).resolve().parent

def build(destination=None):
    target = Path(destination) if destination else ROOT / "dist"
    target.mkdir(parents=True, exist_ok=True)
    html = (ROOT / "ui/index.html").read_text(encoding="utf-8")
    start = html.index("async function api(")
    end = html.index("async function task(", start)
    html = html[:start] + "const api = browserApi;\n" + html[end:]
    html = html.replace("</main></div><script>", '</main></div><script src="./bridge.js"></script><script>', 1)
    html = html.replace("Local engine", "Browser engine")
    html = html.replace("Local workspace", "Browser workspace")
    html = html.replace("Files stay on this computer.<br>No cloud account required.",
                        "Workbooks stay in your browser.<br>Internet required to load Python.")
    html = html.replace("Load sample data</button>", "Load sample data</button>", 1)
    html = html.replace("Generating fictional workbooks…", "Loading Python and generating sample workbooks…")
    html = html.replace("Inspecting workbook headers…", "Loading engine and inspecting headers…")
    html = html.replace("token='__LOCAL_TOKEN__', ", "")
    if "const api = browserApi;" not in html or 'src="./bridge.js"' not in html or "fetch('/api/" in html:
        raise RuntimeError("Browser API integration failed")
    (target / "index.html").write_text(html, encoding="utf-8")
    for name in ("excel_consolidator.py", "studio_core.py"):
        shutil.copyfile(ROOT / name, target / name)
    for name in ("worker.js", "bridge.js"):
        shutil.copyfile(ROOT / "web" / name, target / name)
    return target

if __name__ == "__main__":
    print(build())
