# Melissa's Botanicals — Label Studio

A simple tool for making print-ready product labels. Open it, pick the product, type what goes on the label, and download a PDF to print.

**Use it:** open the website link (GitHub Pages), or download `index.html` and double-click it. It works offline and needs no account.

## Making a label
1. **Create new label → Type it in → Essential oil.**
2. Pick **Single oil** or **Formula**, then **5ml** or **15ml**.
3. Find the product in the UPC list. The barcode always comes from this list. If the product isn't on it, the label prints without a barcode.
4. Type the details. The preview updates as you type.
5. **Download full sheet (30 labels)** and print it on **OnlineLabels OL875** sheets at **100% / "Actual size"** (never "Fit to page"). Test on plain paper first.

**Find a label** lists every label already made, by category: EO Singles, EO Formulas, Hydrosols, Honey, each lotion, and Moisturizer. Tap one to print it again.

Saved labels are kept in the browser on that computer. Use **Download a backup** / **Restore from a backup** (at the bottom of Find a label) to move them to another computer.

## Label sheets
| Product | Sheet |
|---|---|
| 5ml & 15ml oils, 1 oz hydrosol, lotion tubs, honey, moisturizer | OnlineLabels OL875WJ, 2.625" × 1", 30 per sheet |
| 4 oz hydrosol | OnlineLabels OL2097WJ, 6" × 2", 5 per sheet |
| 10ml & 30ml bottles | Avery Presta 94233, 1-13/16" × 2-3/16", 12 per sheet |
| Lotion bottles | OnlineLabels OL250WJ (4" × 1.5") and OL700WJ (4" × 1.75") |

Only the essential oil labels are built so far; the others show "Template coming".

## Updating the app
Everything is built into the single file `index.html` from the files in `source/`:

- `source/studio_src.html` — the app (layout, screens, logic)
- `source/upc.json` — the UPC list built into the app (from `UPC Codes for All Products.xlsx`)
- `source/logo_paths.json`, `source/logo_2026.svg` — the logo
- `source/fonts/` — URW Gothic (the label font)
- `source/vendor/` — pdf-lib and fontkit (make the PDFs in the browser)
- `source/label_builder.py` — the same labels from the command line (identical output)

After changing the UPC spreadsheet or the app:

```
python3 source/build_studio.py --upc-xlsx "source/UPC Codes for All Products.xlsx"
```

then commit the new `index.html`. The website updates within a minute or two.

## Notes
- This site is public: anyone with the link can open it. It contains the label design and the UPC numbers, nothing private.
- `samples/` has French Lavender 5ml and 15ml sheets as examples.
- Third-party parts: see `NOTICE.md`.
