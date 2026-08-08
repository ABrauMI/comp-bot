"""
GPS Impact — header utilities
Call apply_header(ws, last_col, title_col) as the FINAL step before wb.save().
This always wins over any prior fill, merge, or image operations.
"""
import os
from PIL import Image as PILImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils import get_column_letter

NAVY = "1F3355"
RED  = "ED492E"
TEAL = "A0D1CD"
WHITE = "FFFFFF"
LOGO_PATH      = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gps_logo_dark.png")
LOGO_WIDTH_PX  = 260   # fixed render width; height is derived from the file
LOGO_MAX_HEIGHT_PX = 45  # row-1 is 50px tall; keep a bit of breathing room

def apply_header(ws, last_col, title_col=4):
    """
    Stamps the GPS Impact header onto rows 1-2.
    Must be called LAST, immediately before wb.save().

    Parameters:
        ws        -- the active worksheet
        last_col  -- last data column (integer), used to fill the full header band
        title_col -- column where title starts (default: 4 = col D, right of logo)
    """
    ws.row_dimensions[1].height = 50
    ws.row_dimensions[2].height = 8   # thin red-bottom divider strip

    # Unmerge any existing header merges in rows 1-2
    stale = [str(m) for m in ws.merged_cells.ranges
             if m.min_row <= 2 and m.max_row >= 1]
    for mr in stale:
        ws.unmerge_cells(mr)

    # Fill every cell navy; row 2 gets red bottom border
    navy_fill = PatternFill("solid", fgColor=NAVY)
    red_bottom = Border(bottom=Side(style="medium", color=RED))
    plain = Border()

    for r in [1, 2]:
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            cell.fill = navy_fill
            cell.value = None
            cell.border = red_bottom if r == 2 else plain

    # Title (spans title_col to title_col+2)
    end_col = title_col + 2
    ws.merge_cells(start_row=1, start_column=title_col,
                   end_row=1,   end_column=end_col)
    title = ws.cell(1, title_col)
    title.value = "LINEAR TV COMPETITIVE REPORT"
    title.font  = Font(name="Calibri", bold=True, size=16, color=WHITE)
    title.alignment = Alignment(horizontal="left", vertical="center")
    title.fill = navy_fill



    # Logo: always rebuild as OneCellAnchor so size is explicit. Derive
    # height from the file's native aspect ratio so a logo swap doesn't
    # silently get stretched. Cap at LOGO_MAX_HEIGHT_PX to stay inside row 1.
    ws._images.clear()
    with PILImage.open(LOGO_PATH) as native:
        nat_w, nat_h = native.size
    target_w = LOGO_WIDTH_PX
    target_h = round(target_w * nat_h / nat_w)
    if target_h > LOGO_MAX_HEIGHT_PX:
        target_h = LOGO_MAX_HEIGHT_PX
        target_w = round(target_h * nat_w / nat_h)
    img = XLImage(LOGO_PATH)
    img.width  = target_w
    img.height = target_h
    marker = AnchorMarker(
        col=0, colOff=pixels_to_EMU(10),
        row=0, rowOff=pixels_to_EMU(9)
    )
    size = XDRPositiveSize2D(pixels_to_EMU(target_w), pixels_to_EMU(target_h))
    img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(img)
