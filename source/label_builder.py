#!/usr/bin/env python3
"""
Melissa's Botanicals -- 5ml / 15ml essential oil label builder.

Builds print-ready vector PDFs on the house template:
  * <out>_single.pdf  -- one label (2.625" x 1") on a small page with a light grey cut guide
  * <out>_sheet.pdf   -- 30 identical labels on OnlineLabels OL875 layout (letter, 3 x 10)

Layout (matches the real template "Cardamom 5ml - No Barcode - Avery 94200.pdf", Dec 2026):
  LEFT   : optional "Uses:" paragraph, "100% Pure Therapeutic ... E.O.", safety copy,
           MelissasBotanicals.com / Minneapolis, / MN 55438 (4.5 pt; 3.5 pt on labels with Uses copy)
  CENTER : 2026 logo (built in), product name, botanical name (italic), optional origin line, size
  RIGHT  : vertical UPC-A barcode (reads bottom-to-top), digits on the right

Requirements: pip install pymupdf openpyxl   (optional: zxing-cpp for the scan test)
The logo is built into this script (LOGO_PATHS); --logo is ignored.
Fonts (URW Gothic) are downloaded from GitHub on first run if not found in ./fonts.

Examples
  # template with placeholders
  python label_builder.py --template --out TEMPLATE_5ml-15ml_Label

  # real label; UPC looked up in the spreadsheet by Title + Volume
  python label_builder.py --line1 "Cardamom" --botanical "Elettaria cardamomum" \
      --size 5ml --upc-xlsx "UPC Codes for All Products.xlsx" --out Cardamom_5ml

  # explicit UPC, two-line name, uses copy, origin
  python label_builder.py --line1 "Corsican" --line2 "Helichrysum" --lookup-name "Helichrysum" \
      --botanical "Helichrysum italicum" --origin "SAPAD, Corsica, France" --size 5ml \
      --eo-line "100% Pure Therapeutic Helichrysum E.O." \
      --uses "Uses: Like Arnica, Helichrysum is used for ..." --upc-xlsx UPC.xlsx --out Helichrysum_5ml
"""
import argparse, json, os, re, sys, urllib.request
import pymupdf as fitz

HERE = os.path.dirname(os.path.abspath(__file__))
PT = 72.0

# ---------------- geometry (points) ----------------
LABEL_W, LABEL_H = 2.625 * PT, 1.0 * PT          # 189 x 72 (the locked label design, unchanged)
SINGLE_MARGIN = 12                                 # page margin around the single label

# Sheet grid: OnlineLabels OL875(WJ) -- 2.5935" x 1" labels, 3 cols x 10 rows, letter sheet.
# The label design itself is still drawn at the locked 2.625" width (LABEL_W above); on this
# narrower OL875 stock the 189pt design is centred inside each 186.73pt label position, which is
# why SHEET_LEFT is offset by half the 2.27pt difference instead of matching the sheet's own
# left margin exactly. See claude/OnlineLabels_5ml-15ml_template.md in the project for the source
# spec (onlinelabels.com/OL875.htm, checked 2026-12-03).
SHEET_LEFT, SHEET_TOP = 15.82 - 1.13, 36.0         # OnlineLabels OL875
SHEET_PITCH_X, SHEET_PITCH_Y = 196.81, 72.0
SHEET_COLS, SHEET_ROWS = 3, 10

# ---- the label design, measured from the real template ----
# "Cardamom 5ml - No Barcode - Avery 94200.pdf" (Dec 2026). Coordinates are label-local points, y down.
# Side panel
LEFT_X0, LEFT_W = 9.0, 54.0                        # left text column: x and wrap width
SIDE_STD, SIDE_SMALL = 4.5, 3.5                    # 4.5 = template size; 3.5 = every label with "Uses:" copy
SIDE_FIRST_BASE = 12.0                             # first baseline at 4.5 pt (top-anchored, as in the template)
LEAD_K = 5.25 / 4.5                                # line spacing = size * LEAD_K
GAP_USES, GAP_EO, GAP_SAFETY = 1.6, 1.6, 2.35      # extra space after each paragraph at 4.5 pt (scaled with size)
SIDE_BOTTOM, SIDE_AVAIL = 68.0, 65.0
# Center column
CX = 103.44                                        # center axis
LOGO_BOTTOM = 40.53                                # bottom of the drop in the logo
NAME_SIZE, NAME_MIN, NAME_MAX_W = 9.68, 6.0, 77.0
NAME_ASC, NAME_LEAD = 0.879, 0.98                  # first name baseline = LOGO_BOTTOM + NAME_ASC*size
BOTANICAL_SIZE, BOT_GAP = 4.74, 5.93
BOT_MIN, BOT_W = 3.6, 77.0                       # long botanical names shrink to fit one line (not below 3.6)
ORIGIN_SIZE, ORIGIN_GAP = 4.5, 5.0
SIZE_SIZE, SIZE_BASE = 6.0, 67.2                   # size line pinned near the bottom (Dec 2026)
# Formula labels: one big name (1-2 lines) centred between the logo and the size line; no botanical/origin.
F_TOP, F_BOTTOM, F_MAX_W, F_MIN, F_CAP, CAP_K, F_LEAD = 43.2, 58.4, 77.0, 7.0, 15.0, 0.74, 1.08
CENTER_LAST = 61.0                                 # last name/botanical/origin baseline must sit above this
# barcode box (vertical): bars run bottom->top
BC_X0 = 166.7                                   # left edge of bars (pushed to the right edge, Dec 2026)
BC_BAR_H = 14.0                                    # bar height (horizontal on the label; narrower, Dec 2026)
BC_GUARD_EXT = 2.4                                 # guard bars extend this far into the digit zone
BC_LEN = 54.0                                      # length of the 95-module symbol (vertical)
BC_DIGIT_SIZE = 4.0
BC_END_DIGIT_SIZE = 3.2

# The 2026 logo (MELISSA'S / spaced BOTANICALS / drop with red heart) as vector paths in label
# coordinates, taken from the real template. Each: d (M/L/C/Z), fill or stroke+width (RGB 0-1).
LOGO_PATHS = json.loads(r'''[{"d":"M 81.07 13.683 C 81.345 14.198 81.585 14.679 81.894 15.126 C 82.204 14.645 82.513 14.095 82.822 13.545 L 83.922 11.552 C 84.437 10.625 84.781 10.04 84.815 9.559 C 85.228 9.594 85.468 9.594 85.709 9.594 C 85.984 9.594 86.362 9.559 86.74 9.559 C 86.808 9.594 86.808 9.765 86.774 9.8 L 86.499 9.834 C 85.777 9.903 85.674 10.109 85.674 10.831 C 85.709 11.93 85.709 13.889 85.812 15.367 C 85.846 15.917 85.846 16.191 86.396 16.226 L 86.774 16.26 C 86.843 16.329 86.843 16.466 86.74 16.535 C 86.259 16.501 85.777 16.501 85.365 16.501 C 84.953 16.501 84.403 16.501 83.922 16.535 C 83.853 16.466 83.819 16.329 83.887 16.26 L 84.231 16.226 C 84.815 16.191 84.815 16.02 84.815 15.332 L 84.781 10.968 C 84.678 11.106 84.231 11.93 83.991 12.343 L 82.96 14.164 C 82.41 15.092 81.894 16.088 81.688 16.569 C 81.654 16.604 81.619 16.604 81.551 16.604 C 81.551 16.604 81.482 16.604 81.448 16.569 C 81.241 15.985 80.692 14.989 80.417 14.473 L 79.351 12.446 C 79.111 11.965 78.87 11.415 78.595 10.934 C 78.527 11.587 78.492 12.205 78.458 12.789 C 78.424 13.442 78.389 14.37 78.389 15.264 C 78.389 16.02 78.458 16.191 78.905 16.226 L 79.351 16.26 C 79.454 16.329 79.42 16.501 79.351 16.535 C 78.939 16.501 78.492 16.501 78.046 16.501 C 77.668 16.501 77.255 16.501 76.843 16.535 C 76.774 16.466 76.74 16.329 76.808 16.26 L 77.083 16.226 C 77.564 16.157 77.736 16.123 77.805 15.367 C 77.874 14.679 77.942 14.095 78.011 13.064 C 78.08 12.205 78.114 11.312 78.149 10.728 C 78.149 10.075 78.08 9.903 77.358 9.834 L 77.152 9.8 C 77.083 9.765 77.118 9.594 77.221 9.559 C 77.564 9.559 77.839 9.594 78.149 9.594 C 78.389 9.594 78.733 9.594 79.111 9.559 C 79.076 9.972 79.351 10.625 79.729 11.277 L 81.07 13.683 M 88.698 11.14 C 88.698 10.04 88.698 9.869 87.977 9.8 L 87.805 9.765 C 87.736 9.731 87.736 9.559 87.839 9.525 C 88.32 9.525 88.733 9.559 89.214 9.559 L 91.447 9.559 C 92.203 9.559 92.891 9.559 93.028 9.525 C 93.097 9.697 93.166 10.453 93.234 10.899 C 93.166 10.968 92.994 11.003 92.925 10.934 C 92.753 10.453 92.65 10.075 92.032 9.937 C 91.791 9.869 91.413 9.869 90.898 9.869 L 90.039 9.869 C 89.695 9.869 89.695 9.903 89.695 10.281 L 89.695 12.411 C 89.695 12.686 89.729 12.686 90.073 12.686 L 90.76 12.686 C 91.241 12.686 91.619 12.652 91.757 12.618 C 91.894 12.583 91.997 12.515 92.032 12.274 L 92.135 11.827 C 92.203 11.759 92.41 11.759 92.444 11.827 C 92.444 12.102 92.41 12.515 92.41 12.893 C 92.41 13.271 92.444 13.683 92.444 13.923 C 92.41 13.992 92.203 13.992 92.135 13.923 L 92.032 13.511 C 91.997 13.305 91.894 13.167 91.654 13.099 C 91.516 13.064 91.207 13.064 90.76 13.064 L 90.073 13.064 C 89.729 13.064 89.695 13.064 89.695 13.339 L 89.695 14.817 C 89.695 15.367 89.729 15.745 89.901 15.917 C 90.039 16.054 90.279 16.157 91.344 16.157 C 92.238 16.157 92.581 16.123 92.856 15.985 C 93.063 15.882 93.372 15.539 93.681 14.989 C 93.784 14.92 93.922 14.954 93.99 15.057 C 93.887 15.435 93.612 16.226 93.441 16.501 C 92.375 16.501 91.344 16.501 90.279 16.501 L 89.214 16.501 C 88.698 16.501 88.32 16.501 87.599 16.501 C 87.53 16.501 87.53 16.329 87.599 16.26 L 87.977 16.226 C 88.664 16.157 88.698 16.02 88.698 14.92 L 88.698 11.14 M 95.537 11.14 C 95.537 10.04 95.502 9.869 94.746 9.8 L 94.437 9.765 C 94.368 9.731 94.403 9.559 94.471 9.525 C 95.124 9.525 95.537 9.559 96.018 9.559 C 96.499 9.559 96.877 9.525 97.495 9.525 C 97.564 9.559 97.564 9.731 97.495 9.765 L 97.221 9.8 C 96.533 9.869 96.499 10.04 96.499 11.14 L 96.499 14.817 C 96.499 15.47 96.533 15.745 96.739 15.951 C 96.877 16.088 97.117 16.191 98.045 16.191 C 99.042 16.191 99.317 16.157 99.489 16.054 C 99.729 15.951 100.038 15.539 100.279 15.023 C 100.348 14.954 100.588 15.023 100.588 15.092 C 100.588 15.195 100.245 16.26 100.073 16.569 C 99.454 16.535 98.355 16.535 97.117 16.535 L 96.018 16.535 C 95.537 16.535 95.124 16.535 94.471 16.569 C 94.403 16.535 94.368 16.363 94.437 16.295 L 94.815 16.26 C 95.502 16.191 95.537 16.054 95.537 14.954 L 95.537 11.14 M 101.997 11.14 C 101.997 10.04 101.997 9.869 101.275 9.8 L 101.001 9.765 C 100.932 9.731 100.932 9.559 101.001 9.525 C 101.619 9.525 101.997 9.559 102.513 9.559 C 102.994 9.559 103.406 9.525 103.99 9.525 C 104.059 9.559 104.093 9.731 104.025 9.765 L 103.715 9.8 C 103.028 9.869 102.994 10.04 102.994 11.14 L 102.994 14.92 C 102.994 16.054 103.028 16.191 103.715 16.26 L 104.025 16.295 C 104.093 16.329 104.059 16.535 103.99 16.569 C 103.406 16.535 102.994 16.535 102.513 16.535 C 101.997 16.535 101.619 16.535 101.001 16.569 C 100.932 16.535 100.932 16.363 101.001 16.295 L 101.275 16.26 C 101.997 16.191 101.997 16.054 101.997 14.92 L 101.997 11.14 M 107.083 16.673 C 106.086 16.673 105.468 16.398 105.262 16.26 C 105.124 16.054 104.952 15.298 104.918 14.817 C 104.987 14.748 105.159 14.714 105.227 14.783 C 105.399 15.298 105.88 16.329 107.255 16.329 C 108.217 16.329 108.698 15.745 108.698 15.126 C 108.698 14.679 108.595 14.164 107.736 13.649 L 106.636 13.03 C 106.052 12.686 105.365 12.068 105.365 11.209 C 105.365 10.212 106.224 9.422 107.77 9.422 C 108.114 9.422 108.561 9.491 108.87 9.559 C 109.007 9.594 109.179 9.628 109.282 9.628 C 109.385 9.869 109.488 10.453 109.488 10.899 C 109.42 10.968 109.248 10.968 109.179 10.934 C 109.042 10.418 108.698 9.731 107.598 9.731 C 106.43 9.731 106.189 10.418 106.189 10.899 C 106.189 11.518 106.739 11.965 107.186 12.205 L 108.114 12.721 C 108.87 13.133 109.592 13.717 109.592 14.714 C 109.592 15.882 108.629 16.673 107.083 16.673 M 112.822 16.673 C 111.825 16.673 111.207 16.398 111 16.26 C 110.863 16.054 110.691 15.298 110.657 14.817 C 110.726 14.748 110.897 14.714 110.966 14.783 C 111.138 15.298 111.619 16.329 112.994 16.329 C 113.956 16.329 114.437 15.745 114.437 15.126 C 114.437 14.679 114.334 14.164 113.475 13.649 L 112.375 13.03 C 111.791 12.686 111.104 12.068 111.104 11.209 C 111.104 10.212 111.963 9.422 113.509 9.422 C 113.853 9.422 114.299 9.491 114.609 9.559 C 114.746 9.594 114.918 9.628 115.021 9.628 C 115.124 9.869 115.227 10.453 115.227 10.899 C 115.158 10.968 114.987 10.968 114.918 10.934 C 114.78 10.418 114.437 9.731 113.337 9.731 C 112.169 9.731 111.928 10.418 111.928 10.899 C 111.928 11.518 112.478 11.965 112.925 12.205 L 113.853 12.721 C 114.609 13.133 115.33 13.717 115.33 14.714 C 115.33 15.882 114.368 16.673 112.822 16.673 M 118.389 13.202 C 118.286 13.442 118.286 13.477 118.595 13.477 L 120.004 13.477 C 120.313 13.477 120.347 13.442 120.244 13.133 L 119.626 11.346 C 119.557 11.106 119.454 10.796 119.385 10.659 L 119.351 10.659 C 119.316 10.728 119.213 11.003 119.076 11.312 L 118.389 13.202 M 120.622 14.164 C 120.519 13.923 120.485 13.889 120.141 13.889 L 118.423 13.889 C 118.148 13.889 118.079 13.923 118.011 14.164 L 117.633 15.298 C 117.461 15.813 117.358 16.088 117.358 16.226 C 117.358 16.329 117.426 16.398 117.701 16.432 L 118.079 16.466 C 118.148 16.501 118.148 16.673 118.045 16.741 C 117.736 16.707 117.392 16.707 116.877 16.707 C 116.499 16.707 116.086 16.707 115.777 16.741 C 115.708 16.673 115.708 16.501 115.777 16.466 L 116.121 16.432 C 116.396 16.398 116.67 16.295 116.808 15.882 C 117.014 15.401 117.323 14.679 117.804 13.477 L 118.973 10.521 C 119.11 10.143 119.179 9.937 119.145 9.765 C 119.42 9.697 119.626 9.491 119.729 9.353 C 119.798 9.353 119.901 9.387 119.901 9.456 C 120.038 9.937 120.244 10.418 120.416 10.899 L 121.962 15.264 C 122.272 16.226 122.444 16.363 122.925 16.432 L 123.234 16.466 C 123.303 16.501 123.268 16.673 123.234 16.741 C 122.753 16.707 122.375 16.707 121.859 16.707 C 121.31 16.707 120.897 16.707 120.554 16.741 C 120.45 16.673 120.45 16.501 120.519 16.466 L 120.863 16.432 C 121.103 16.398 121.241 16.329 121.241 16.226 C 121.241 16.123 121.206 15.917 121.103 15.642 L 120.622 14.164 M 124.437 10.178 C 124.437 10.934 123.784 11.484 122.959 11.69 C 122.856 11.655 122.822 11.552 122.89 11.449 C 123.337 11.277 123.852 10.968 123.852 10.487 C 123.852 10.075 123.44 9.869 123.2 9.869 C 123.028 9.834 122.856 9.765 122.856 9.525 C 122.856 9.387 122.993 9.078 123.474 9.078 C 123.99 9.078 124.437 9.559 124.437 10.178 M 127.598 16.673 C 126.602 16.673 125.983 16.398 125.742 16.26 C 125.605 16.054 125.468 15.298 125.433 14.817 C 125.502 14.748 125.674 14.714 125.708 14.783 C 125.88 15.298 126.361 16.329 127.736 16.329 C 128.732 16.329 129.213 15.745 129.213 15.126 C 129.213 14.679 129.11 14.164 128.251 13.649 L 127.117 13.03 C 126.533 12.686 125.846 12.068 125.846 11.209 C 125.846 10.212 126.739 9.422 128.251 9.422 C 128.629 9.422 129.041 9.491 129.351 9.559 C 129.522 9.594 129.66 9.628 129.763 9.628 C 129.866 9.869 129.969 10.453 129.969 10.899 C 129.935 10.968 129.729 10.968 129.694 10.934 C 129.522 10.418 129.213 9.731 128.079 9.731 C 126.945 9.731 126.67 10.418 126.67 10.899 C 126.67 11.518 127.254 11.965 127.667 12.205 L 128.629 12.721 C 129.351 13.133 130.107 13.717 130.107 14.714 C 130.107 15.882 129.11 16.673 127.598 16.673","fill":[0.0,0.0,0.0]},{"d":"M 104.118 24.694 C 104.118 24.745 104.067 24.796 104.067 24.848 C 102.684 29.817 98.996 31.303 98.996 35.093 C 99.047 38.065 101.659 40.37 104.221 40.319 C 106.731 40.268 109.088 37.962 109.139 34.991 C 109.088 30.995 105.45 30.022 104.118 24.694","fill":[1.0,1.0,1.0]},{"d":"M 104.117 24.694 C 104.117 24.746 104.066 24.797 104.066 24.848 C 102.683 29.816 98.995 31.301 98.995 35.091 C 99.047 38.061 101.659 40.366 104.219 40.315 C 106.729 40.264 109.085 37.959 109.136 34.989 C 109.085 30.994 105.449 30.021 104.117 24.694","stroke":[0.0,0.0,0.0],"width":0.2585},{"d":"M 106.585 32.819 C 105.867 32.255 105.099 32.358 104.484 33.126 L 103.921 34.048 L 103.408 33.126 C 102.845 32.358 102.076 32.255 101.359 32.819 C 100.642 33.434 100.54 34.509 101.103 35.227 L 103.972 38.864 L 106.841 35.227 C 107.455 34.509 107.302 33.434 106.585 32.819","fill":[0.698,0.161,0.18]},{"d":"M 106.581 32.819 C 105.864 32.256 105.096 32.358 104.482 33.126 L 103.918 34.048 L 103.407 33.126 C 102.843 32.358 102.075 32.256 101.359 32.819 C 100.642 33.433 100.54 34.508 101.103 35.225 L 103.97 38.86 L 106.837 35.225 C 107.451 34.508 107.297 33.433 106.581 32.819","stroke":[0.0,0.0,0.0],"width":0.256},{"d":"M 76.993 19.261 C 78 19.261 78.504 19.646 78.504 20.414 C 78.504 20.582 78.462 20.743 78.378 20.896 C 78.294 21.049 78.185 21.157 78.051 21.221 L 78.051 21.232 C 78.289 21.273 78.49 21.398 78.652 21.607 C 78.815 21.816 78.896 22.047 78.896 22.301 C 78.896 22.667 78.762 22.955 78.496 23.166 C 78.229 23.377 77.879 23.482 77.446 23.482 L 76.444 23.482 L 76.444 19.261 Z M 76.97 21.131 L 77.121 21.131 C 77.364 21.131 77.549 21.1 77.676 21.039 C 77.802 20.977 77.89 20.899 77.939 20.804 C 77.987 20.708 78.011 20.582 78.011 20.426 C 78.011 20.295 77.992 20.18 77.953 20.081 C 77.913 19.983 77.83 19.9 77.704 19.832 C 77.577 19.765 77.385 19.732 77.127 19.732 L 76.97 19.732 Z M 77.39 23.012 C 77.707 23.012 77.95 22.949 78.118 22.824 C 78.286 22.699 78.37 22.514 78.37 22.267 C 78.37 22.028 78.275 21.849 78.084 21.73 C 77.894 21.611 77.618 21.551 77.256 21.551 L 76.97 21.551 L 76.97 23.012 Z M 83.916 23.572 C 83.513 23.572 83.142 23.475 82.802 23.28 C 82.462 23.086 82.195 22.821 81.999 22.483 C 81.803 22.145 81.705 21.775 81.705 21.372 C 81.705 20.984 81.805 20.62 82.004 20.28 C 82.204 19.941 82.475 19.671 82.816 19.471 C 83.157 19.272 83.524 19.172 83.916 19.172 C 84.304 19.172 84.671 19.271 85.016 19.469 C 85.361 19.666 85.633 19.935 85.83 20.275 C 86.028 20.614 86.127 20.98 86.127 21.372 C 86.127 21.775 86.029 22.145 85.833 22.483 C 85.637 22.821 85.37 23.086 85.033 23.28 C 84.695 23.475 84.323 23.572 83.916 23.572 Z M 85.601 21.372 C 85.601 21.058 85.526 20.77 85.377 20.507 C 85.228 20.244 85.024 20.038 84.767 19.888 C 84.509 19.739 84.224 19.664 83.91 19.664 C 83.604 19.664 83.322 19.74 83.062 19.891 C 82.803 20.042 82.6 20.248 82.452 20.507 C 82.305 20.766 82.231 21.054 82.231 21.372 C 82.231 21.685 82.31 21.975 82.469 22.242 C 82.628 22.509 82.836 22.715 83.093 22.861 C 83.351 23.006 83.625 23.079 83.916 23.079 C 84.207 23.079 84.481 23.006 84.739 22.861 C 84.996 22.715 85.204 22.511 85.363 22.248 C 85.521 21.985 85.601 21.693 85.601 21.372 Z M 91.291 19.261 L 91.291 19.743 L 90.289 19.743 L 90.289 23.482 L 89.763 23.482 L 89.763 19.743 L 88.761 19.743 L 88.761 19.261 Z M 95.791 19.082 L 97.806 23.482 L 97.241 23.482 L 96.76 22.424 L 94.823 22.424 L 94.341 23.482 L 93.776 23.482 Z M 95.041 21.943 L 96.541 21.943 L 95.791 20.235 Z M 100.626 19.06 L 103.794 22.379 L 103.794 19.261 L 104.32 19.261 L 104.32 23.655 L 101.152 20.336 L 101.152 23.482 L 100.626 23.482 Z M 108.097 19.261 L 108.097 23.482 L 107.571 23.482 L 107.571 19.261 Z M 114.478 19.457 L 114.478 20.067 C 114.321 19.933 114.146 19.83 113.952 19.76 C 113.758 19.689 113.562 19.653 113.364 19.653 C 113.069 19.653 112.792 19.73 112.533 19.883 C 112.274 20.036 112.069 20.245 111.92 20.51 C 111.771 20.775 111.696 21.064 111.696 21.377 C 111.696 21.687 111.772 21.974 111.923 22.239 C 112.074 22.504 112.276 22.712 112.527 22.863 C 112.779 23.015 113.055 23.09 113.353 23.09 C 113.562 23.09 113.761 23.053 113.949 22.978 C 114.138 22.904 114.314 22.795 114.478 22.654 L 114.478 23.275 C 114.306 23.372 114.126 23.446 113.938 23.496 C 113.75 23.546 113.56 23.572 113.37 23.572 C 112.974 23.572 112.606 23.474 112.264 23.278 C 111.923 23.082 111.655 22.817 111.461 22.483 C 111.267 22.149 111.17 21.786 111.17 21.394 C 111.17 20.991 111.27 20.619 111.469 20.277 C 111.669 19.936 111.942 19.666 112.287 19.469 C 112.632 19.271 113.008 19.172 113.415 19.172 C 113.605 19.172 113.79 19.195 113.969 19.242 C 114.148 19.288 114.318 19.36 114.478 19.457 Z M 119.19 19.082 L 121.205 23.482 L 120.64 23.482 L 120.158 22.424 L 118.221 22.424 L 117.74 23.482 L 117.175 23.482 Z M 118.44 21.943 L 119.94 21.943 L 119.19 20.235 Z M 124.601 19.261 L 124.601 23.001 L 125.883 23.001 L 125.883 23.482 L 124.075 23.482 L 124.075 19.261 Z M 131.044 19.81 L 130.624 20.062 C 130.545 19.931 130.453 19.832 130.347 19.765 C 130.24 19.698 130.107 19.664 129.946 19.664 C 129.76 19.664 129.596 19.722 129.454 19.838 C 129.312 19.954 129.241 20.095 129.241 20.263 C 129.241 20.398 129.291 20.514 129.389 20.613 C 129.488 20.712 129.633 20.797 129.823 20.868 L 130.131 20.985 C 130.486 21.12 130.749 21.288 130.92 21.489 C 131.092 21.691 131.178 21.946 131.178 22.256 C 131.178 22.64 131.046 22.956 130.783 23.202 C 130.52 23.448 130.202 23.572 129.829 23.572 C 129.5 23.572 129.214 23.463 128.97 23.247 C 128.725 23.03 128.577 22.745 128.525 22.39 L 129.056 22.278 C 129.056 22.506 129.135 22.696 129.291 22.849 C 129.448 23.002 129.642 23.079 129.874 23.079 C 130.09 23.079 130.274 23.001 130.425 22.844 C 130.576 22.687 130.652 22.491 130.652 22.256 C 130.652 22.073 130.597 21.922 130.487 21.803 C 130.376 21.683 130.189 21.568 129.924 21.456 L 129.633 21.332 C 129.297 21.191 129.06 21.034 128.922 20.862 C 128.784 20.691 128.715 20.491 128.715 20.263 C 128.715 19.95 128.835 19.69 129.076 19.482 C 129.317 19.275 129.611 19.172 129.958 19.172 C 130.193 19.172 130.404 19.227 130.59 19.337 C 130.777 19.447 130.928 19.605 131.044 19.81 Z","fill":[0,0,0]}]''')

BLACK = (0, 0, 0)
GUIDE = (0.75, 0.75, 0.75)

FIXED_SAFETY = "Use undiluted. Use olive oil to remove from skin. Keep away from children. Avoid contact with eyes."
FIXED_ADDRESS = ["MelissasBotanicals.com", "Minneapolis,", "MN 55438"]
DEFAULT_EO_LINE = "100% Pure Therapeutic Essential Oils."

FONT_URL = "https://raw.githubusercontent.com/ArtifexSoftware/urw-base35-fonts/master/fonts/{}.otf"
FONTS = {"book": "URWGothic-Book", "obl": "URWGothic-BookOblique", "demi": "URWGothic-Demi"}

# ---------------- UPC helpers ----------------
L_CODES = ["0001101", "0011001", "0010011", "0111101", "0100011",
           "0110001", "0101111", "0111011", "0110111", "0001011"]

def upc_check_digit(first11):
    d = [int(c) for c in first11]
    s = 3 * sum(d[0::2]) + sum(d[1::2])
    return (10 - s % 10) % 10

def validate_upc(upc):
    upc = str(upc).strip()
    if len(upc) != 12 or not upc.isdigit():
        raise ValueError(f"UPC must be 12 digits, got {upc!r}")
    if upc_check_digit(upc[:11]) != int(upc[11]):
        raise ValueError(f"UPC {upc} fails the check digit (expected {upc_check_digit(upc[:11])})")
    return upc

def upc_modules(upc):
    """Return the 95-module pattern string and a parallel list marking guard modules."""
    left = "".join(L_CODES[int(c)] for c in upc[:6])
    right = "".join("".join("1" if b == "0" else "0" for b in L_CODES[int(c)]) for c in upc[6:])
    pattern = "101" + left + "01010" + right + "101"
    guard = [True] * 3 + [False] * 42 + [True] * 5 + [False] * 42 + [True] * 3
    # first and last digit bars are extended too on UPC-A
    for i in range(3, 10):
        guard[i] = True
    for i in range(85, 92):
        guard[i] = True
    return pattern, guard

def lookup_upc(xlsx, title, volume):
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    norm = lambda s: " ".join(str(s or "").split()).lower()
    hits = []
    for ws in wb:
        for row in ws.iter_rows(values_only=True):
            if not row or len(row) < 3:
                continue
            if norm(row[0]) == norm(title) and norm(row[1]).replace(" ", "") == norm(volume).replace(" ", ""):
                hits.append(str(row[2]).strip())
    hits = sorted(set(hits))
    if not hits:
        raise LookupError(f"No UPC for Title={title!r} Volume={volume!r} in {xlsx}. Check the exact spelling in the sheet.")
    if len(hits) > 1:
        raise LookupError(f"More than one UPC for {title!r} {volume!r}: {hits}")
    return hits[0]

# ---------------- fonts / logo ----------------
def font_path(key):
    name = FONTS[key]
    for d in (os.path.join(HERE, "fonts"), HERE, os.getcwd(), os.path.join(os.getcwd(), "fonts")):
        p = os.path.join(d, name + ".otf")
        if os.path.exists(p):
            return p
    os.makedirs(os.path.join(os.getcwd(), "fonts"), exist_ok=True)
    p = os.path.join(os.getcwd(), "fonts", name + ".otf")
    try:
        urllib.request.urlretrieve(FONT_URL.format(name), p)
        return p
    except Exception as e:
        print(f"WARNING: could not get font {name} ({e}); falling back to Helvetica", file=sys.stderr)
        return None

class Fonts:
    def __init__(self):
        self.files = {k: font_path(k) for k in FONTS}
        self.objs = {k: (fitz.Font(fontfile=f) if f else fitz.Font("helv")) for k, f in self.files.items()}

    def register(self, page):
        for k, f in self.files.items():
            if f:
                page.insert_font(fontname="mb" + k, fontfile=f)

    def name(self, k):
        return ("mb" + k) if self.files[k] else "helv"

    def width(self, k, text, size):
        return self.objs[k].text_length(text, fontsize=size)

def draw_svg_path(page, ox, oy, d, fill=None, stroke=None, width=0):
    """Draw an absolute M/L/C/Z path (label coordinates) at offset ox, oy."""
    sh = page.new_shape()
    tok = re.findall(r"[MLCZ]|-?\d*\.?\d+(?:e-?\d+)?", d)
    i, cur, start = 0, None, None
    P = lambda x, y: fitz.Point(ox + float(x), oy + float(y))
    while i < len(tok):
        c = tok[i]; i += 1
        if c == "M":
            cur = start = P(tok[i], tok[i + 1]); i += 2
        elif c == "L":
            q = P(tok[i], tok[i + 1]); i += 2; sh.draw_line(cur, q); cur = q
        elif c == "C":
            a, b, q = P(tok[i], tok[i + 1]), P(tok[i + 2], tok[i + 3]), P(tok[i + 4], tok[i + 5]); i += 6
            sh.draw_bezier(cur, a, b, q); cur = q
        elif c == "Z":
            if cur is not None and start is not None and (cur.x != start.x or cur.y != start.y):
                sh.draw_line(cur, start)
            cur = start
    if fill is not None:
        sh.finish(color=None, fill=tuple(fill), width=0, closePath=False, even_odd=False)
    else:
        sh.finish(color=tuple(stroke), fill=None, width=width, closePath=False)
    sh.commit()

def draw_logo(page, ox, oy):
    for e in LOGO_PATHS:
        draw_svg_path(page, ox, oy, e["d"], fill=e.get("fill"), stroke=e.get("stroke"), width=e.get("width", 0))

# ---------------- text layout helpers ----------------
def wrap(fonts, key, text, size, maxw):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if fonts.width(key, t, size) <= maxw or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines

def side_at(fonts, spec, size):
    k, lead = size / SIDE_STD, size * LEAD_K
    paras, gaps = [], []
    if spec.get("uses"):
        paras.append(wrap(fonts, "book", spec["uses"], size, LEFT_W)); gaps.append(GAP_USES * k)
    paras.append(wrap(fonts, "book", spec.get("eo_line") or DEFAULT_EO_LINE, size, LEFT_W)); gaps.append(GAP_EO * k)
    paras.append(wrap(fonts, "book", FIXED_SAFETY, size, LEFT_W)); gaps.append(GAP_SAFETY * k)
    paras.append(list(FIXED_ADDRESS))
    n = sum(len(p) for p in paras)
    span = (n - 1) * lead + sum(gaps[:len(paras) - 1])
    return dict(size=size, lead=lead, paras=paras, gaps=gaps, span=span, height=span + size * 0.95)

def side_layout(fonts, spec):
    """4.5 pt top-anchored like the template; 3.5 pt centred when there's more copy (labels with Uses)."""
    std = side_at(fonts, spec, SIDE_STD)
    if SIDE_FIRST_BASE + std["span"] + SIDE_STD * 0.25 <= SIDE_BOTTOM:
        std.update(first=SIDE_FIRST_BASE, fits=True, mode="standard"); return std
    sm = side_at(fonts, spec, SIDE_SMALL)
    sm.update(first=(LABEL_H - sm["height"]) / 2 + SIDE_SMALL * 0.8, fits=sm["height"] <= SIDE_AVAIL, mode="small")
    return sm

def center_layout(fonts, spec):
    names = [t for t in (spec.get("line1"), spec.get("line2")) if t]
    maxw = max((fonts.width("book", t, 1) for t in names), default=0)
    s = NAME_SIZE
    if maxw * s > NAME_MAX_W:
        s = NAME_MAX_W / maxw
    def bottom(sz):
        b = LOGO_BOTTOM + NAME_ASC * sz + (NAME_LEAD * sz if len(names) > 1 else 0); gap = BOT_GAP
        if spec.get("botanical"): b += gap; gap = ORIGIN_GAP
        if spec.get("origin"): b += gap
        return b
    if bottom(s) > CENTER_LAST:
        fixed = bottom(0) - LOGO_BOTTOM; per = NAME_ASC + (NAME_LEAD if len(names) > 1 else 0)
        s = min(s, (CENTER_LAST - LOGO_BOTTOM - fixed) / per)
    s = int(s * 100) / 100
    return dict(names=names, size=s, fits=s >= NAME_MIN, shrunk=s < NAME_SIZE - 0.005)

# ---------------- drawing ----------------
def draw_barcode(page, ox, oy, upc, fonts):
    """Vertical UPC-A. Symbol length runs bottom->top, digits on the right."""
    pattern, guard = upc_modules(upc)
    m = BC_LEN / 95.0
    y_bottom = oy + LABEL_H - (LABEL_H - BC_LEN) / 2.0      # centred vertically
    x0 = ox + BC_X0
    sh = page.new_shape()
    i = 0
    while i < 95:
        if pattern[i] == "1":
            j = i
            while j < 95 and pattern[j] == "1" and guard[j] == guard[i]:
                j += 1
            ext = BC_GUARD_EXT if guard[i] else 0.0
            r = fitz.Rect(x0, y_bottom - j * m, x0 + BC_BAR_H + ext, y_bottom - i * m)
            sh.draw_rect(r)
            i = j
        else:
            i += 1
    sh.finish(color=None, fill=BLACK, width=0)
    sh.commit()
    # digits (rotated, reading bottom->top), placed to the right of the bars
    dx = x0 + BC_BAR_H + 0.6
    def put(text, u_center, size):
        w = fonts.width("book", text, size)
        # rotate=90: text runs upward; insertion point is the baseline start
        base_x = dx + size * 0.74
        page.insert_text(fitz.Point(base_x, y_bottom - u_center * m + w / 2), text,
                         fontname=fonts.name("book"), fontsize=size, rotate=90, color=BLACK)
    put(upc[1:6], 3 + 21, BC_DIGIT_SIZE)             # left half digits centre
    put(upc[6:11], 50 + 21, BC_DIGIT_SIZE)           # right half digits centre
    # number-system and check digits outside the symbol ends
    put(upc[0], -4.5, BC_END_DIGIT_SIZE)
    put(upc[11], 95 + 4.5, BC_END_DIGIT_SIZE)

def draw_barcode_placeholder(page, ox, oy, fonts):
    y_bottom = oy + LABEL_H - (LABEL_H - BC_LEN) / 2.0
    r = fitz.Rect(ox + BC_X0, y_bottom - BC_LEN - 5, ox + BC_X0 + BC_BAR_H + BC_GUARD_EXT + 5.5, y_bottom + 5)
    page.draw_rect(r, color=(0.55, 0.55, 0.55), width=0.4, dashes="[1.2 1.2] 0")
    t = "UPC BARCODE"
    s = 4.2
    w = fonts.width("book", t, s)
    page.insert_text(fitz.Point((r.x0 + r.x1) / 2 + s * 0.35, (r.y0 + r.y1) / 2 + w / 2), t,
                     fontname=fonts.name("book"), fontsize=s, rotate=90, color=(0.55, 0.55, 0.55))

def formula_layout(fonts, spec):
    words = (spec.get("line1") or "").split()
    if not words:
        return dict(lines=[], size=F_CAP, max=F_CAP, fits=True)
    H = F_BOTTOM - F_TOP
    opts = []
    def add(lines):
        w = max(fonts.width("book", l, 1) for l in lines)
        opts.append(dict(lines=lines, max=min(F_MAX_W / w, H / (CAP_K + (len(lines) - 1) * F_LEAD))))
    add([" ".join(words)])
    if len(words) > 1:
        best = None
        for i in range(1, len(words)):
            a, b = " ".join(words[:i]), " ".join(words[i:])
            mx = max(fonts.width("book", a, 1), fonts.width("book", b, 1))
            if best is None or mx < best[2]:
                best = (a, b, mx)
        add([best[0], best[1]])
    max_all = min(F_CAP, max(o["max"] for o in opts))
    ns = spec.get("name_size")
    size = min(ns, max_all) if ns else max_all
    size = int(size * 100) / 100
    ok = [o for o in opts if o["max"] >= size - 1e-6]
    pick = ok[0] if ok else max(opts, key=lambda o: o["max"])
    return dict(lines=pick["lines"], size=size, max=int(max_all * 100) / 100, fits=max_all >= F_MIN)

def draw_label(page, ox, oy, spec, fonts, guide=False):
    if guide:
        page.draw_rect(fitz.Rect(ox, oy, ox + LABEL_W, oy + LABEL_H), color=GUIDE, width=0.3, radius=0.12)

    # ---- left column ----
    S = side_layout(fonts, spec)
    if not S["fits"]:
        raise ValueError("Left-panel copy is too long to fit; shorten the Uses text.")
    y = oy + S["first"]
    for pi, para in enumerate(S["paras"]):
        for li, line in enumerate(para):
            page.insert_text(fitz.Point(ox + LEFT_X0, y), line, fontname=fonts.name("book"), fontsize=S["size"], color=BLACK)
            if li < len(para) - 1:
                y += S["lead"]
        if pi < len(S["paras"]) - 1:
            y += S["lead"] + S["gaps"][pi]

    # ---- center column ----
    draw_logo(page, ox, oy)
    def centered(text, key, size, baseline):
        w = fonts.width(key, text, size)
        page.insert_text(fitz.Point(ox + CX - w / 2, oy + baseline), text, fontname=fonts.name(key), fontsize=size, color=BLACK)
    if spec.get("kind") == "formula":
        F = formula_layout(fonts, spec)
        if not F["fits"]:
            raise ValueError("This formula name is too long for the label; shorten it.")
        s = max(F["size"], F_MIN); n = len(F["lines"])
        block = CAP_K * s + (n - 1) * F_LEAD * s
        b = F_TOP + ((F_BOTTOM - F_TOP) - block) / 2 + CAP_K * s
        for i, l in enumerate(F["lines"]):
            if i:
                b += F_LEAD * s
            centered(l, "book", s, b)
        centered(spec["size"], "book", SIZE_SIZE, SIZE_BASE)
        if spec.get("upc"):
            draw_barcode(page, ox, oy, spec["upc"], fonts)
        return
    Z = center_layout(fonts, spec)
    if not Z["fits"]:
        raise ValueError("Too much text in the middle of the label: put the name on one line or drop the origin.")
    ns = Z["size"]
    base = LOGO_BOTTOM + NAME_ASC * ns
    for i, t in enumerate(Z["names"]):
        if i:
            base += NAME_LEAD * ns
        centered(t, "book", ns, base)
    gap = BOT_GAP
    if spec.get("botanical"):
        base += gap
        w = fonts.width("obl", spec["botanical"], 1)
        bs = max(BOT_MIN, min(BOTANICAL_SIZE, int(BOT_W / w * 100) / 100)) if w else BOTANICAL_SIZE
        centered(spec["botanical"], "obl", bs, base)
        gap = ORIGIN_GAP
    if spec.get("origin"):
        base += gap; centered(spec["origin"], "book", ORIGIN_SIZE, base)
    centered(spec["size"], "book", SIZE_SIZE, SIZE_BASE)

    # ---- barcode ----
    if spec.get("upc"):
        draw_barcode(page, ox, oy, spec["upc"], fonts)
    elif spec.get("template"):
        draw_barcode_placeholder(page, ox, oy, fonts)   # placeholder only on the blank template

def build(spec, out_base, logo_path=None):
    fonts = Fonts()
    outs = []

    doc = fitz.open()
    page = doc.new_page(width=LABEL_W + 2 * SINGLE_MARGIN, height=LABEL_H + 2 * SINGLE_MARGIN)
    fonts.register(page)
    draw_label(page, SINGLE_MARGIN, SINGLE_MARGIN, spec, fonts, guide=True)
    p1 = out_base + "_single.pdf"
    doc.save(p1, garbage=3, deflate=True); outs.append(p1)

    doc = fitz.open()
    page = doc.new_page(width=8.5 * PT, height=11 * PT)
    fonts.register(page)
    for r in range(SHEET_ROWS):
        for c in range(SHEET_COLS):
            draw_label(page, SHEET_LEFT + c * SHEET_PITCH_X, SHEET_TOP + r * SHEET_PITCH_Y, spec, fonts)
    p2 = out_base + "_OL875_sheet.pdf"
    doc.save(p2, garbage=3, deflate=True); outs.append(p2)
    return outs

def scan_test(pdf_path, expect):
    try:
        import zxingcpp
        from PIL import Image
    except ImportError:
        return "skipped (pip install zxing-cpp pillow to enable)"
    doc = fitz.open(pdf_path)
    pix = doc[0].get_pixmap(dpi=600)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    found = {r.text for r in zxingcpp.read_barcodes(img)}
    found |= {r.text for r in zxingcpp.read_barcodes(img.rotate(-90, expand=True))}
    norm = {f[-12:] if len(f) == 13 and f.startswith("0") else f for f in found}
    return "PASS" if expect in norm else f"FAIL (decoded {sorted(found) or 'nothing'})"

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", action="store_true", help="build the blank template with placeholders")
    ap.add_argument("--line1"); ap.add_argument("--line2", default="")
    ap.add_argument("--botanical", default=""); ap.add_argument("--origin", default="")
    ap.add_argument("--size", default="5ml", help="5ml or 15ml")
    ap.add_argument("--uses", default="", help="optional product-specific 'Uses:' paragraph")
    ap.add_argument("--eo-line", default=DEFAULT_EO_LINE)
    ap.add_argument("--upc", default="", help="12-digit UPC (skips the spreadsheet lookup)")
    ap.add_argument("--no-barcode", action="store_true", help="leave the barcode area empty")
    ap.add_argument("--upc-xlsx", default="", help="UPC spreadsheet to look the code up in")
    ap.add_argument("--lookup-name", default="", help="Title as written in the UPC sheet (default: line1 + line2)")
    ap.add_argument("--formula", action="store_true", help="formula label: one big name, no botanical/origin")
    ap.add_argument("--name-size", type=float, default=0, help="formula name size in pt (default: best fit)")
    ap.add_argument("--logo", default="")
    ap.add_argument("--out", required=True, help="output file base name (no extension)")
    a = ap.parse_args()

    if a.template:
        spec = dict(line1="Product Name", line2="", botanical="Genus species",
                    origin="Origin · Region · Country", size=a.size,
                    uses="Uses: Optional product-specific copy goes here. Keep it to a few short lines.",
                    eo_line="100% Pure Therapeutic Product Name E.O.", upc="", template=True)
    else:
        if not a.line1:
            ap.error("--line1 is required (or use --template)")
        upc = ""
        if not a.no_barcode:
            if a.upc:
                upc = a.upc
            elif a.upc_xlsx:
                title = a.lookup_name or " ".join(t for t in (a.line1, a.line2) if t)
                upc = lookup_upc(a.upc_xlsx, title, a.size)
                print(f"UPC lookup: {title} {a.size} -> {upc}")
            else:
                ap.error("give --upc, --upc-xlsx, or --no-barcode")
            upc = validate_upc(upc)
        spec = dict(line1=a.line1, line2=a.line2, botanical=a.botanical, origin=a.origin, size=a.size,
                    uses=a.uses, eo_line=a.eo_line, upc=upc)
        if a.formula:
            spec.update(kind="formula", line1=" ".join(t for t in (a.line1, a.line2) if t), line2="", botanical="", origin="",
                        name_size=a.name_size or None)

    outs = build(spec, a.out, a.logo or None)
    for o in outs:
        print("wrote", o)
    if spec.get("upc"):
        print("scan test (single):", scan_test(outs[0], spec["upc"]))

if __name__ == "__main__":
    main()
