"""Build the single-file Label Studio app (../index.html) from studio_src.html.

Run from anywhere:  python3 source/build_studio.py
To refresh the UPC list first:  python3 source/build_studio.py --upc-xlsx "source/UPC Codes for All Products.xlsx"

Everything the app needs is put inside index.html (fonts, logo, UPC list, PDF libraries),
so the page works offline and on GitHub Pages with no other files.
"""
import argparse, base64, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
P = lambda *a: os.path.join(HERE, *a)


def upc_from_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []
    for ws in wb:
        for r in list(ws.iter_rows(values_only=True))[1:]:
            if r and r[0] and r[2]:
                rows.append([str(r[0]).strip(), str(r[1] or "").strip(), str(r[2]).strip()])
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--upc-xlsx", help="rebuild upc.json from this spreadsheet (columns Title | Volume | UPC)")
    ap.add_argument("--out", default=os.path.join(HERE, "..", "index.html"))
    a = ap.parse_args()

    if a.upc_xlsx:
        json.dump(upc_from_xlsx(a.upc_xlsx), open(P("upc.json"), "w"))
    rows, seen, out = json.load(open(P("upc.json"))), set(), []
    for r in rows:
        if tuple(r) in seen:
            continue
        seen.add(tuple(r)); out.append(r)

    b64 = lambda p: base64.b64encode(open(p, "rb").read()).decode()
    h = open(P("studio_src.html")).read()
    for k, v in {
        "__FONT_BOOK__": b64(P("fonts", "URWGothic-Book.otf")),
        "__FONT_OBL__": b64(P("fonts", "URWGothic-BookOblique.otf")),
        "__LOGO_SVG__": b64(P("logo_2026.svg")),
        "__LOGO_PATHS__": open(P("logo_paths.json")).read(),
        "__HY_ASSETS__": open(P("hydrosol_assets.json")).read(),
        "__SEED_LABELS__": json.dumps(json.load(open(P("saved_labels.json"), encoding="utf-8")), ensure_ascii=False).replace("<", "\\u003c"),
        "__FONT_JB__": b64(P("fonts", "MBJostBook.ttf")),
        "__FONT_JM__": b64(P("fonts", "MBJostMed.ttf")),
        "__FONT_NR__": b64(P("fonts", "MBNunitoR.ttf")),
        "__FONT_NM__": b64(P("fonts", "MBNunitoM.ttf")),
        "__FONT_NBI__": b64(P("fonts", "MBNunitoBI.ttf")),
        "__UPC__": json.dumps(out).replace("<", "\\u003c"),
    }.items():
        h = h.replace(k, v)
    h = h.replace("<script>__PDFLIB__</script>", "<script>" + open(P("vendor", "pdf-lib.min.js")).read() + "</script>", 1)
    h = h.replace("<script>__FONTKIT__</script>", "<script>" + open(P("vendor", "fontkit.umd.min.js")).read() + "</script>", 1)
    h = h.replace("�", "\\ufffd")
    open(a.out, "w").write(h)
    print("wrote", os.path.normpath(a.out), f"({len(h) / 1e6:.2f} MB)")


if __name__ == "__main__":
    main()
