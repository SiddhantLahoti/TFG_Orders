from copy import copy
from collections import OrderedDict
import os
import openpyxl
import io
from openpyxl.drawing.image import Image

import zipfile


# ---------------------------------------------------------
# Configuration & File Mapping
# ---------------------------------------------------------
INPUT_FILE = "TFG ORDERS.xlsx"

TEMPLATE_FILES = {
    "ring": "Ring Format.xlsx",
    "earring": "Earring Format.xlsx",
    "necklace_pendant": "Necklace & Pendant Format.xlsx",
    "bracelet": "Bracelet Format.xlsx",
    "bangle": "Bangle Format.xlsx",
}

# Extract the template logos once to the folder
LOGO_FILES = []
with zipfile.ZipFile("Ring Format.xlsx", "r") as z:
  for filename in z.namelist():
    if filename.startswith("xl/media/image"):
      ext = filename.split(".")[-1]
      local_name = f"extracted_{os.path.basename(filename)}"
      with open(local_name, "wb") as f:
        f.write(z.read(filename))
      LOGO_FILES.append(local_name)
      

def classify_style(style_num):
  """Determines which template to use based on the style number prefix."""
  if not style_num:
    return None

  s = str(style_num).strip()

  # 1. Ignore leading 'L-'
  if s.upper().startswith("L-"):
    s = s[2:].strip()

  s_upper = s.upper()

  # 2. Check prefixes (BR must precede B)
  if s_upper.startswith("IGR"):
    return "ring"
  elif s_upper.startswith("BR"):
    return "bracelet"
  elif s_upper.startswith("B"):
    return "bangle"
  elif s_upper.startswith("PN") or s_upper.startswith("NC"):
    return "necklace_pendant"
  elif s_upper.startswith("R"):
    return "ring"
  elif s_upper.startswith("E"):
    return "earring"
  else:
    return "not_classified"


def extract_and_combine_orders(ws):
  """Extracts Style # (col B), Qty (col G), and Customer PO # (col L),

  and combines rows having the same (Style #, Customer PO #).
  """
  # OrderedDict preserves order of appearance
  combined = OrderedDict()

  # Row 1 is header, data starts at row 2
  for row in range(2, ws.max_row + 1):
    style_val = ws.cell(row=row, column=2).value  # Column B
    qty_val = ws.cell(row=row, column=7).value  # Column G
    po_val = ws.cell(row=row, column=12).value  # Column L

    # Skip completely empty or summary total rows
    if style_val is None or po_val is None:
      continue

    style_clean = str(style_val).strip()
    po_clean = str(po_val).strip()

    # Convert quantity to numeric
    try:
      qty = int(qty_val) if float(qty_val).is_integer() else float(qty_val)
    except (ValueError, TypeError):
      qty = 0

    key = (style_clean, po_clean)
    if key in combined:
      combined[key] += qty
    else:
      combined[key] = qty

  return combined

def apply_exact_column_widths(ws_source, ws_target):
  """Expands multi-column range widths (min to max) so every single column

  from A through W receives its exact template width.
  """
  for col_dim in ws_source.column_dimensions.values():
    width = col_dim.width
    if width is not None:
      min_col = col_dim.min if col_dim.min is not None else 1
      max_col = col_dim.max if col_dim.max is not None else min_col
      # Apply the width to all columns in this range (A to Z)
      for col_idx in range(min_col, min(max_col + 1, 30)):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws_target.column_dimensions[col_letter].width = width

def append_product_template(ws_out, ws_template, start_row, style_num, qty, po):
  max_r = ws_template.max_row
  max_c = ws_template.max_column
  row_offset = start_row - 1

# 1. Copy exact row heights from template
  for r in range(1, max_r + 1):
      target_r = r + row_offset
      if (
          r in ws_template.row_dimensions
          and ws_template.row_dimensions[r].height is not None
      ):
        ws_out.row_dimensions[target_r].height = ws_template.row_dimensions[
            r
        ].height
      else:
        ws_out.row_dimensions[target_r].height = 39.9

  # 2. Copy cells with exact styles
  for r in range(1, max_r + 1):
    target_r = r + row_offset
    for c in range(1, max_c + 1):
      src = ws_template.cell(row=r, column=c)
      tgt = ws_out.cell(row=target_r, column=c)

      tgt.value = src.value
      if src.has_style:
        tgt.font = copy(src.font)
        tgt.border = copy(src.border)
        tgt.fill = copy(src.fill)
        tgt.number_format = copy(src.number_format)
        tgt.protection = copy(src.protection)
        tgt.alignment = copy(src.alignment)

  # 3. Insert product data into coordinates N2, V2, N3
  ws_out.cell(row=2 + row_offset, column=14).value = style_num  # N2
  ws_out.cell(row=2 + row_offset, column=22).value = qty  # V2
  ws_out.cell(row=3 + row_offset, column=14).value = po  # N3

  # 4. Copy merged cell ranges
  for rng in ws_template.merged_cells.ranges:
    ws_out.merge_cells(
      start_row=rng.min_row + row_offset,
      start_column=rng.min_col,
      end_row=rng.max_row + row_offset,
      end_column=rng.max_col,
    )

# 5. Insert template logo directly from directory
  if os.path.exists("extracted_image1.jpeg"):
    img = Image("extracted_image1.jpeg")
    img.width = 180
    img.height = 70
    ws_out.add_image(img, f"A{start_row}")

  return target_r


def main():
  if not os.path.exists(INPUT_FILE):
    print(f"Error: '{INPUT_FILE}' not found in the directory.")
    return

  # Pre-load templates into memory
  templates = {}
  for key, filename in TEMPLATE_FILES.items():
    if os.path.exists(filename):
      templates[key] = openpyxl.load_workbook(filename)
    else:
      print(f"Warning: Template file '{filename}' not found.")

  wb_input = openpyxl.load_workbook(INPUT_FILE, data_only=True)

  for sheet_name in wb_input.sheetnames:
    print(f"\nProcessing tab: {sheet_name}...")
    ws_in = wb_input[sheet_name]

    # Combine rows with identical Style and PO
    combined_orders = extract_and_combine_orders(ws_in)
    print(f"Found {len(combined_orders)} combined order item(s).")

    # Create a fresh workbook
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = sheet_name[:31]

    # 1. Match default row height and view settings
    ref_template_ws = list(templates.values())[0].active
    ws_out.sheet_format.defaultRowHeight = (
        ref_template_ws.sheet_format.defaultRowHeight
    )
    ws_out.views.sheetView[0].showGridLines = True

    # 2. Apply complete, expanded column widths from the template
    apply_exact_column_widths(ref_template_ws, ws_out)

    # 3. Initialize row trackers before starting the loop
    current_row = 1
    items_written = 0

    for (style_num, po_num), qty in combined_orders.items():
      category = classify_style(style_num)

      if category == "not_classified" or category not in templates:
        print(f"  [FLAGGED] Style '{style_num}' is Not Classified. Skipping...")
        continue

      ws_template = templates[category].active

      # Append product block
      last_used_row = append_product_template(
                ws_out=ws_out,
                ws_template=ws_template,
                start_row=current_row,
                style_num=style_num,
                qty=qty,
                po=po_num,
            )

      items_written += 1
      # Leave 2 blank rows between each product block
      current_row = last_used_row + 3

    # Save output file
    safe_name = "".join(
        c for c in sheet_name if c.isalnum() or c in (" ", "_", "-")
    ).strip()
    out_file_name = f"Output_{safe_name}.xlsx"
    wb_out.save(out_file_name)
    print(f"Successfully saved {items_written} items to '{out_file_name}'.")


if __name__ == "__main__":
  main()