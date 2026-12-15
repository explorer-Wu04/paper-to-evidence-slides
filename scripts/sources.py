"""Local source ledger. Pages are physical PDF pages, numbered from one."""
import argparse, hashlib, json, re, shutil, subprocess, unicodedata, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


def dump(path, obj):
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def norm(t):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", t).replace("\xad", "").replace("−", "-"))


def run(cmd, timeout=75):
    q = subprocess.run(list(map(str, cmd)), capture_output=True, timeout=timeout)
    if q.returncode:
        raise RuntimeError(q.stderr.decode("utf8", "replace")[:350] or str(q.returncode))
    return q.stdout.decode("utf8", "replace")


def pages(p):
    if p.suffix.lower() == ".pdf":
        if shutil.which("pdftotext"):
            s = run(["pdftotext", "-layout", "-enc", "UTF-8", p, "-"]).split("\f")
            return s[:-1] if s and not s[-1].strip() else s
        try:
            import fitz
            with fitz.open(p) as doc:
                if doc.needs_pass:
                    raise ValueError("encrypted PDF")
                return [pg.get_text(sort=True) for pg in doc]
        except ImportError:
            import pypdfium2
            doc = pypdfium2.PdfDocument(p)
            return [pg.get_textpage().get_text_range() for pg in doc]
    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p) as z:
            xml = ET.fromstring(z.read("word/document.xml"))
            return ["\n".join("".join(t.text or "" for t in a.findall(".//{*}t"))
                              for a in xml.findall(".//{*}p"))]
    return p.read_text(encoding="utf-8-sig").split("\f")


def index(paths, target):
    out = Path(target)
    out.mkdir(parents=True, exist_ok=True)
    book = {}
    for i, p in enumerate(paths, 1):
        key = f"S{i}"
        rec = book[key] = {"file": str(p.resolve()), "pages": {}}
        try:
            rec["sha256"] = sha(p)
            for j, text in enumerate(pages(p), 1):
                name = f"{key}-{j:04}.txt"
                (out / name).write_text(text, encoding="utf8")
                tags = re.findall(r"(?i)(?:\bfig(?:ure)?s?\.?|\btable|图|表)\s*[SＡA]?\d+[a-z]?", text)
                rec["pages"][j] = dict(path=name, chars=len(text.strip()),
                                       labels=sorted(set(tags)), inspect_scan=len(norm(text)) < 60)
            print(key, p.name, len(rec["pages"]), "pages")
        except Exception as ex:
            rec["error"] = str(ex)
            print(key, p.name, "extraction failed:", ex)
    dump(out / "index.json", book)


def crop(p, page, rect, out, dpi):
    # Fractional x,y,width,height in the rendered, rotated page. Keep all tick labels.
    x, y, w, h = rect
    if min(x,y) < 0 or min(w,h) <= 0 or max(x+w,y+h) > 1.000001 or page < 1:
        raise ValueError("crop outside page")
    if shutil.which("pdftoppm"):
        run(["pdftoppm", "-f", page, "-l", page, "-singlefile", "-r", dpi,
             "-png", p, Path(out).with_suffix("")])
        if rect == [0,0,1,1]:
            return
        from PIL import Image
        with Image.open(out) as im:
            img = im.crop(tuple(round(v) for v in (x*im.width,y*im.height,(x+w)*im.width,(y+h)*im.height)))
        img.save(out)
    else:
        import fitz
        with fitz.open(p) as doc:
            pg = doc[page-1]
            a,b = pg.rect.width,pg.rect.height
            pg.get_pixmap(dpi=dpi, clip=fitz.Rect(x*a,y*b,(x+w)*a,(y+h)*b)).save(out)


def check(e, root, book):
    s, n = e["source"], str(e["page"])
    rec = book.get(s, {})
    if not rec or not Path(rec["file"]).is_file():
        return "missing_source"
    if not e.get("locator") or not e.get("supports"):
        return "missing_anchor"
    if rec.get("pages") and n not in rec["pages"]:
        return "missing_page"
    if e.get("visual_check") and e.get("region"):
        return "visual_review_recorded"
    row = rec.get("pages", {}).get(n)
    if not row:
        return "missing_page"
    q = norm(e.get("quote", ""))
    if not q:
        return "unverified"
    t = norm((root / row["path"]).read_text(encoding="utf8"))
    if q not in t:
        return "quote_mismatch"
    if len(q) < 6 or t.count(q) > 1:
        return "ambiguous_quote"
    return "quote_located"


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("files", nargs="+", type=Path)
    parser.add_argument("--out", default="ledger")
    parser.add_argument("--page", type=int)
    parser.add_argument("--rect", type=float, nargs=4, default=[0,0,1,1])
    parser.add_argument("--dpi", type=int, default=180)
    a = parser.parse_args()
    if a.page is None:
        index(a.files, a.out)
    else:
        if not a.out.endswith(".png"):
            parser.error("provide --out file.png")
        crop(a.files[0], a.page, a.rect, a.out, a.dpi)
