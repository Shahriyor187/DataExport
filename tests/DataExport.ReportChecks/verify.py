from pathlib import Path
from playwright.sync_api import sync_playwright

def check_html(source: Path, out: Path):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, channel="chrome")
        page = browser.new_page(viewport={"width": 420, "height": 720})
        requests = []
        page.on("request", lambda request: requests.append(request.url))
        page.goto(source.resolve().as_uri())
        assert page.locator("h1").inner_text() == "Browser report"
        assert page.locator("tbody tr").count() == 100
        assert page.locator("tbody tr").first.locator("td").first.inner_text() == "Ўзбекистон"
        assert page.locator("tbody tr").nth(1).locator("td").first.inner_text() == "<script>window.fixtureExecuted=true</script>"
        assert page.locator("script, iframe, img, object").count() == 0
        assert page.evaluate("window.fixtureExecuted === undefined")
        assert page.locator("th").first.evaluate("(e) => getComputedStyle(e).backgroundColor") == "rgb(36, 70, 107)"
        assert page.locator("tbody tr").nth(1).evaluate("(e) => getComputedStyle(e).backgroundColor") == "rgb(241, 245, 249)"
        assert page.evaluate("document.documentElement.scrollWidth <= window.innerWidth")
        assert not any(url.startswith(("http:", "https:")) for url in requests)
        page.screenshot(path=str(out / (source.stem + "-mobile.png")), full_page=False)
        page.set_viewport_size({"width": 1280, "height": 900})
        page.screenshot(path=str(out / (source.stem + "-desktop.png")), full_page=False)
        page.emulate_media(media="print")
        assert page.locator("thead").evaluate("(e) => getComputedStyle(e).display") == "table-header-group"
        page.pdf(path=str(out / (source.stem + "-print.pdf")), format="A4", print_background=True)
        browser.close()

import json
import re
import subprocess
import sys
from PIL import Image

root = Path(sys.argv[1])
out = root / "rendered"
out.mkdir(exist_ok=True)
def run(args):
    return subprocess.check_output(args, text=True)
def pdf_check(name, phrases):
    pdf = out / (name + ".pdf")
    text = run(["pdftotext", "-layout", str(pdf), "-"])
    for phrase in phrases:
        assert re.search(r"(?<!\w)" + re.escape(phrase) + r"(?!\w)", text), (name, phrase, text)
    subprocess.run(["pdftoppm", "-r", "110", "-png", str(pdf), str(out / name)], check=True)
    images = sorted(out.glob(name + "-*.png"))
    assert images, name
    with Image.open(images[0]) as im:
        count = sum(1 for r,g,b in im.convert("RGB").getdata() if abs(r-36)<8 and abs(g-70)<8 and abs(b-107)<8)
    assert count > 100, (name, count)
    return {"pages":len(images),"accentPixelsFirstPage":count}

for name in ("sections", "populated"):
    subprocess.run(["libreoffice", "-env:UserInstallation="+(out/"lo-profile").resolve().as_uri(), "--headless",
                    "--convert-to", "pdf", "--outdir", str(out), str(root/(name+".xlsx"))], check=True, timeout=90)
report = {
    "sections":pdf_check("sections", ["Regional report", "North region", "South region", "Alpha", "Delta", "Summary", "90", "300"]),
    "populated":pdf_check("populated", ["Template report", "Alpha", "Beta", "Grand total", "150"])
}
check_html(root/"report.html", out)
printed = out/"report-print.pdf"
info = run(["pdfinfo", str(printed)])
pages = int(re.search(r"^Pages:\s+(\d+)", info, re.M).group(1))
assert pages >= 2
for page in range(1, pages+1):
    text = run(["pdftotext", "-f", str(page), "-l", str(page), str(printed), "-"])
    assert "Name" in text and "Amount" in text, (page, text)
assert "Row 100" in run(["pdftotext", str(printed), "-"])
report["html"] = {"printedPages":pages,"browserChecks":"passed"}
(out/"report.json").write_text(json.dumps(report,indent=2)+"\n")
print(json.dumps(report,indent=2))
