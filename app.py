from collections import Counter, OrderedDict
from copy import copy
import io
import os
import zipfile
import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.utils import column_index_from_string, get_column_letter
import pandas as pd
import streamlit as st

# ---------------------------------------------------------
# Page Config & Template Mapping
# ---------------------------------------------------------
st.set_page_config(page_title="TFG Order Processor", layout="wide")

TEMPLATE_FILES = {
    "ring": "Ring Format.xlsx",
    "earring": "Earring Format.xlsx",
    "necklace_pendant": "Necklace & Pendant Format.xlsx",
    "bracelet": "Bracelet Format.xlsx",
    "bangle": "Bangle Format.xlsx",
}


def ensure_logo_extracted():
  """Extracts the logo from Ring Format.xlsx if not already present."""
  if os.path.exists("extracted_image1.jpeg"):
    return "extracted_image1.jpeg"
  if os.path.exists("Ring Format.xlsx"):
    with zipfile.ZipFile("Ring Format.xlsx", "r") as z:
      for filename in z.namelist():
        if filename.startswith("xl/media/image"):
          local_name = f"extracted_{os.path.basename(filename)}"
          with open(local_name, "wb") as f:
            f.write(z.read(filename))
          return local_name
  return None


def classify_style(style_num):
  if not style_num:
    return "not_classified"
  s = str(style_num).strip()
  if s.upper().startswith("L-"):
    s = s[2:].strip()
  if s.upper().startswith("BL-"):
    s = s[3:].strip()
  s_upper = s.upper()
  
  if s_upper.startswith("IGR"):
    return "ring"
  elif s_upper.startswith("BR") or s_upper.startswith("BO"):
    return "bracelet"
  elif s_upper.startswith("B"):
    return "bangle"
  elif s_upper.startswith("PN") or s_upper.startswith("NC") or s_upper.startswith("P"):
    return "necklace_pendant"
  elif s_upper.startswith("R"):
    return "ring"
  elif s_upper.startswith("E"):
    return "earring"
  else:
    return "not_classified"


def extract_and_combine_orders(ws, style_col_idx, qty_col_idx, po_col_idx):
  combined = OrderedDict()
  raw_count = 0

  for row in range(2, ws.max_row + 1):
    style_val = ws.cell(row=row, column=style_col_idx).value
    qty_val = ws.cell(row=row, column=qty_col_idx).value
    po_val = ws.cell(row=row, column=po_col_idx).value

    if style_val is None or po_val is None:
      continue

    raw_count += 1
    style_clean = str(style_val).strip()
    po_clean = str(po_val).strip()

    try:
      qty = int(qty_val) if float(qty_val).is_integer() else float(qty_val)
    except (ValueError, TypeError):
      qty = 0

    key = (style_clean, po_clean)
    if key in combined:
      combined[key] += qty
    else:
      combined[key] = qty

  return combined, raw_count


def apply_exact_column_widths(ws_source, ws_target):
  for col_dim in ws_source.column_dimensions.values():
    width = col_dim.width
    if width is not None:
      min_col = col_dim.min if col_dim.min is not None else 1
      max_col = col_dim.max if col_dim.max is not None else min_col
      for col_idx in range(min_col, min(max_col + 1, 30)):
        col_letter = get_column_letter(col_idx)
        ws_target.column_dimensions[col_letter].width = width


def append_product_template(
    ws_out, ws_template, start_row, style_num, qty, po, logo_path
):
  max_r = ws_template.max_row
  max_c = ws_template.max_column
  row_offset = start_row - 1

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

  ws_out.cell(row=2 + row_offset, column=14).value = style_num  # N2
  ws_out.cell(row=2 + row_offset, column=22).value = qty  # V2
  ws_out.cell(row=3 + row_offset, column=14).value = po  # N3

  for rng in ws_template.merged_cells.ranges:
    ws_out.merge_cells(
        start_row=rng.min_row + row_offset,
        start_column=rng.min_col,
        end_row=rng.max_row + row_offset,
        end_column=rng.max_col,
    )

  if logo_path and os.path.exists(logo_path):
    img = Image(logo_path)
    img.width = 180
    img.height = 70
    ws_out.add_image(img, f"A{start_row}")

  return target_r


# ---------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------
st.title("TFG Orders Processor")

uploaded_file = st.file_uploader("Upload TFG ORDERS Excel file", type=["xlsx"])

if uploaded_file:
  # Check if template files exist in the repo
  missing_templates = [
      f for f in TEMPLATE_FILES.values() if not os.path.exists(f)
  ]
  if missing_templates:
    st.error(f"Missing template files in repository: {missing_templates}")
    st.stop()

  logo_path = ensure_logo_extracted()

  # Load input workbook
  wb_input = openpyxl.load_workbook(uploaded_file, data_only=True)
  first_ws = wb_input[wb_input.sheetnames[0]]

  # Build dynamic column options (e.g., "B (Style Number)")
  col_options = []
  letter_to_option = {}
  for col_idx in range(1, first_ws.max_column + 1):
    letter = get_column_letter(col_idx)
    header_val = first_ws.cell(row=1, column=col_idx).value
    label = f"{letter} — {header_val}" if header_val else letter
    col_options.append(label)
    letter_to_option[letter] = label

  st.subheader("Column Mapping")
  col1, col2, col3 = st.columns(3)

  with col1:
    style_choice = st.selectbox(
        "Style Number Column",
        options=col_options,
        index=col_options.index(letter_to_option["B"])
        if "B" in letter_to_option
        else 0,
    )
  with col2:
    qty_choice = st.selectbox(
        "Quantity Column",
        options=col_options,
        index=col_options.index(letter_to_option["G"])
        if "G" in letter_to_option
        else 0,
    )
  with col3:
    po_choice = st.selectbox(
        "Customer PO Column",
        options=col_options,
        index=col_options.index(letter_to_option["L"])
        if "L" in letter_to_option
        else 0,
    )

  if st.button("Process Orders", type="primary"):
    style_idx = column_index_from_string(style_choice.split(" — ")[0])
    qty_idx = column_index_from_string(qty_choice.split(" — ")[0])
    po_idx = column_index_from_string(po_choice.split(" — ")[0])

    # Load all template workbooks
    templates = {
        k: openpyxl.load_workbook(v) for k, v in TEMPLATE_FILES.items()
    }
    ref_template_ws = list(templates.values())[0].active

    # Create single master output workbook
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)  # Remove default blank sheet

    # 1. Pre-extract all tabs first to get exact total item count for the progress bar
    all_sheets_data = []
    for sheet_name in wb_input.sheetnames:
      combined_orders, raw_rows = extract_and_combine_orders(
          wb_input[sheet_name], style_idx, qty_idx, po_idx
      )
      all_sheets_data.append((sheet_name, combined_orders, raw_rows))

    total_items = sum(len(orders) for _, orders, _ in all_sheets_data)
    processed_items = 0
    progress_bar = st.progress(0, text=f"Starting... (0/{total_items} items)")

    # 2. Process each tab and build Excel sheets
    for sheet_name, combined_orders, raw_rows in all_sheets_data:
      ws_out = wb_out.create_sheet(title=sheet_name[:31])
      ws_out.sheet_format.defaultRowHeight = (
          ref_template_ws.sheet_format.defaultRowHeight
      )
      ws_out.views.sheetView[0].showGridLines = True
      apply_exact_column_widths(ref_template_ws, ws_out)

      current_row = 1
      classification_counts = Counter()
      not_classified_list = []
      item_details_list = []

      for (style_num, po_num), qty in combined_orders.items():
        category = classify_style(style_num)
        classification_counts[category] += 1

        # Record details for display table
        item_details_list.append({
            "Style Number": style_num,
            "Customer PO": po_num,
            "Quantity": qty,
            "Category": category.replace("_", " ").title(),
        })

        # Update live progress counter
        processed_items += 1
        if total_items > 0:
          pct = int((processed_items / total_items) * 100)
          progress_bar.progress(
              pct,
              text=(
                  f"Processing {processed_items}/{total_items}: {style_num}"
                  f" (PO: {po_num})"
              ),
          )

        if category == "not_classified" or category not in templates:
          not_classified_list.append({
              "Style Number": style_num,
              "Customer PO": po_num,
              "Combined Qty": qty,
          })
          continue

        ws_template = templates[category].active
        last_used_row = append_product_template(
            ws_out=ws_out,
            ws_template=ws_template,
            start_row=current_row,
            style_num=style_num,
            qty=qty,
            po=po_num,
            logo_path=logo_path,
        )
        current_row = last_used_row + 3

      # --- Display Summary Metrics per Tab ---
      st.divider()
      st.subheader(f"Results for Tab: `{sheet_name}`")

      m1, m2, m3, m4 = st.columns(4)
      m1.metric("Raw Rows Found", raw_rows)
      m2.metric("Unique Combined Styles", len(combined_orders))
      m3.metric("Duplicates Merged", raw_rows - len(combined_orders))
      m4.metric("Not Classified", classification_counts["not_classified"])

      # Classification Breakdown Table
      breakdown_data = [
          {"Category": k.replace("_", " ").title(), "Count": v}
          for k, v in classification_counts.items()
      ]
      st.write("**Classification Breakdown:**")
      st.dataframe(
          pd.DataFrame(breakdown_data),
          use_container_width=True,
          hide_index=True,
      )

      # Itemized Details Table
      st.write("**All Processed Styles & Orders:**")
      st.dataframe(
          pd.DataFrame(item_details_list),
          use_container_width=True,
          hide_index=True,
      )

      if not_classified_list:
        with st.expander(
            f"⚠️ View {len(not_classified_list)} Unclassified Items (Skipped)"
        ):
          st.dataframe(
              pd.DataFrame(not_classified_list),
              use_container_width=True,
              hide_index=True,
          )

    progress_bar.progress(
        100, text=f"Completed! Processed {processed_items}/{total_items} items."
    )

    # Save master workbook to memory buffer for download
    output_buffer = io.BytesIO()
    wb_out.save(output_buffer)
    output_buffer.seek(0)

    st.divider()
    st.download_button(
        label="📥 Download Final Combined Excel File",
        data=output_buffer,
        file_name="Final_Processed_Orders.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )