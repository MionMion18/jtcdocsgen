"""Page settings and default configuration."""

from openpyxl.worksheet.page import PageMargins

# A4 page settings
PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7

# Margins (in inches for openpyxl)
MARGINS = PageMargins(
    left=0.7,
    right=0.7,
    top=0.75,
    bottom=0.75,
    header=0.3,
    footer=0.3,
)

# Content sheet column widths (12-column grid, A-L)
# A4 portrait printable width ≒ 19.6cm → Excel units ≒ 93
# All columns uniform width
COL_WIDTH = 7.75

# Total columns in grid
GRID_COLS = 12  # A through L

# ── Uniform row/column sizing ──────────────────────────
# Default row height (points). All rows use this unless content overflows.
DEFAULT_ROW_HEIGHT = 18.0

# Max characters per line for text wrapping.
# Column B width 7.75 ≒ 7 chars. Text overflows visually across C-L (11 cols).
# 全角文字は約2倍幅なので、全角主体で約40文字、半角主体で約80文字。
# 混在を想定して加重平均的に設定。
LINE_WIDTH_CHARS = 80  # half-width equivalent characters per line

# Image settings
IMAGE_MAX_WIDTH = 600
IMAGE_MAX_HEIGHT = 400

# Page break: approximate rows per A4 page
# A4 height=297mm ≈ 842pt, top+bottom margins=0.75in*2=108pt, header+footer=0.3in*2=43pt
# Printable height ≈ 842 - 108 - 43 = 691pt
# Rows per page ≈ 691 / DEFAULT_ROW_HEIGHT
ROWS_PER_PAGE = int((842 - 108 - 43) / DEFAULT_ROW_HEIGHT)
