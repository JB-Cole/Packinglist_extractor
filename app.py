# # app.py
# """
# Streamlit-ready Packing List Table Extractor (pdfplumber, coordinate-based)

# What it does
# - Upload a PDF
# - Detect table headers using a "Description anchor" (multilingual) + lightweight companion check
# - Derive column boundaries from the header row (by X coordinates)
# - Extract rows by Y clustering (coordinate-based, NOT token-splitting)
# - Robust end-of-table detection:
#   1) totals / summary markers
#   2) structural section markers (shipper/consignee/weights/no. pkgs, etc.)
#   3) a new header appears below (multi-table pages)
#   4) empty/invalid streak fallback
# - Handles 1-row tables (no minimum row count requirement)
# - User selects RAW columns to extract (by detected header labels)
# - Exports Excel with ONLY extracted content (no labels/header row)

# Install
# - pip install streamlit pdfplumber pandas openpyxl

# Run
# - streamlit run app.py
# """

# import io
# import re
# import unicodedata
# from dataclasses import dataclass
# from typing import Dict, List, Optional, Tuple

# import pdfplumber
# import pandas as pd
# import streamlit as st


# # -----------------------------
# # Normalization helpers
# # -----------------------------
# def normalize_text(s: str) -> str:
#     s = (s or "").strip()
#     s = unicodedata.normalize("NFKD", s)
#     s = "".join(ch for ch in s if not unicodedata.combining(ch))
#     return s.lower()


# def looks_numeric(s: str) -> bool:
#     s = (s or "").strip().replace(",", "")
#     return bool(re.match(r"^\d+(\.\d+)?$", s))


# def contains_any(text: str, syns: set[str]) -> bool:
#     t = normalize_text(text)
#     return any(normalize_text(s) in t for s in syns)


# def contains_any_near_start(text: str, syns: set[str], max_chars: int = 35) -> bool:
#     t = normalize_text(text)[:max_chars]
#     return any(normalize_text(s) in t for s in syns)


# # -----------------------------
# # Multilingual anchors & markers
# # -----------------------------
# DESCRIPTION_SYNONYMS = {
#     "tube sizes", #"description", "desc", "description of goods", "product description",
#     # FR
#     "description", "designation", "désignation",
#     # ES
#     "descripcion", "descripción",
#     # PT
#     "descricao", "descrição",
#     # DE
#     "bezeichnung", "warenbezeichnung",
#     # IT
#     "descrizione",
#     # NL
#     "omschrijving",
#     # TR
#     "aciklama", "açıklama",
#     # AR
#     "الوصف",
#     # ZH
#     "描述",
# }

# TABLE_COMPANION_SYNONYMS = {
#     # quantity-ish
#     "part no", #"quantity", "qty", "quant.", "qte", "quantite", "quantité", "cantidad", "quantidade",
#     #"menge", "anzahl", "quantita", "quantità", "aantal", "miktar", "الكمية", "数量",
#     # units
#     "weight", #"unit", "uom", "units", "unite", "unité", "unidad", "unidades", "unidade",
#     #"einheit", "birim", "الوحدة", "单位",
#     # packages / pieces
#     "pcs", "pieces", "packages", "pkgs", "ctns", "cartons", "bags", "cones", "sets", "pkgs.",
#     # weights / measures
#     "net", "gross", "weight", "n.w", "g.w", "measurement", "measure", "cbm", "m3", "m2",
#     "kg", "kgs", "poids", "peso", "gewicht", "重量", "净重", "毛重",
#     # indexing / marks
#     "item", "no", "nº", "nr", "marks", "mark", "line", "linha", "序号", "编号",
#     # container
#     "container #", "container no",
# }

# TOTAL_SYNONYMS = {
#     # EN
#     "total", "totals", "grand total", "subtotal", "sub total", "sum", "summary",
#     # FR
#     "totaux", "sous-total", "sous total", "somme",
#     # ES
#     "totales", "subtotal", "suma", "resumen",
#     # PT
#     "totais", "subtotal", "soma", "resumo",
#     # DE
#     "gesamt", "summe", "zwischensumme", "gesamtbetrag",
#     # IT
#     "totale", "totali", "subtotale", "somma",
#     # NL
#     "totaal", "subtotaal", "som",
#     # TR
#     "toplam", "ara toplam",
#     # AR
#     "الإجمالي", "المجموع", "إجمالي", "المجموع الكلي",
#     # ZH
#     "合计", "总计", "小计",
# }

# STRUCTURAL_END_SYNONYMS = {
#     # Packages
#     "no. pkgs", "no pkgs", "number of packages", "packages", "pkgs", "ctns", "cartons",
#     "nombre de colis", "nb. colis", "colis",
#     "numero de bultos", "número de bultos", "bultos",
#     "numero colli", "colli",
#     "aantal colli",
#     "koli adedi",
#     "عدد الطرود",
#     "件数", "包装数量",

#     # Weights blocks
#     "gross weight", "gross wt", "g.w", "g.w.",
#     "poids brut", "peso bruto", "bruttogewicht", "peso lordo", "毛重", "الوزن الإجمالي",
#     "net weight", "net wt", "n.w", "n.w.",
#     "poids net", "peso neto", "nettogewicht", "peso netto", "净重", "الوزن الصافي",

#     # Parties / sections
#     "shipper", "exporter", "consignor", "expediteur", "expéditeur", "remitente", "exportador",
#     "gonderici", "gönderici", "发货人",
#     "consignee", "importer", "receiver", "destinataire", "consignatario", "destinatario",
#     "alici", "alıcı", "收货人",
#     "notify party", "notification",
#     "signature", "stamp",
# }


# # -----------------------------
# # Data structures
# # -----------------------------
# @dataclass
# class ColumnSpec:
#     label: str
#     left: float
#     right: float


# @dataclass
# class TableSpec:
#     table_id: str
#     page_number: int
#     header_top: float
#     header_bottom: float
#     header_text: str
#     columns: List[ColumnSpec]


# # -----------------------------
# # Geometry helpers
# # -----------------------------
# def group_words_into_lines(words: List[dict], y_tol: float = 3.0) -> List[List[dict]]:
#     """Cluster words into lines by y-position."""
#     if not words:
#         return []
#     words_sorted = sorted(words, key=lambda w: (w["top"], w["x0"]))
#     lines: List[List[dict]] = []
#     for w in words_sorted:
#         if not lines:
#             lines.append([w])
#             continue
#         last = lines[-1]
#         if abs(w["top"] - last[0]["top"]) <= y_tol:
#             last.append(w)
#         else:
#             lines.append([w])
#     for ln in lines:
#         ln.sort(key=lambda w: w["x0"])
#     return lines


# def join_words(line_words: List[dict]) -> str:
#     return " ".join(w["text"] for w in line_words).strip()


# def split_header_into_cells(line_words: List[dict], gap_threshold: float = 18.0) -> List[List[dict]]:
#     """Split a header line into 'cells' by detecting large x-gaps."""
#     if not line_words:
#         return []
#     cells: List[List[dict]] = []
#     current = [line_words[0]]
#     for prev, w in zip(line_words, line_words[1:]):
#         gap = w["x0"] - prev["x1"]
#         if gap >= gap_threshold:
#             cells.append(current)
#             current = [w]
#         else:
#             current.append(w)
#     cells.append(current)
#     return cells


# def build_columns_from_header_cells(header_cells: List[List[dict]], page_width: float) -> List[ColumnSpec]:
#     """Convert header cell x-centers into column boundaries."""
#     cell_infos = []
#     for cell in header_cells:
#         x0 = min(w["x0"] for w in cell)
#         x1 = max(w["x1"] for w in cell)
#         label = join_words(cell)
#         center = (x0 + x1) / 2.0
#         cell_infos.append((label, center))

#     cell_infos.sort(key=lambda t: t[1])
#     if len(cell_infos) < 2:
#         return []

#     centers = [c for _, c in cell_infos]
#     labels = [lab for lab, _ in cell_infos]

#     cols: List[ColumnSpec] = []
#     for i, lab in enumerate(labels):
#         if i == 0:
#             left = 0.0
#             right = (centers[i] + centers[i + 1]) / 2.0
#         elif i == len(labels) - 1:
#             left = (centers[i - 1] + centers[i]) / 2.0
#             right = page_width
#         else:
#             left = (centers[i - 1] + centers[i]) / 2.0
#             right = (centers[i] + centers[i + 1]) / 2.0
#         cols.append(ColumnSpec(label=lab, left=left, right=right))
#     return cols


# def column_for_word(w: dict, columns: List[ColumnSpec]) -> Optional[str]:
#     x_center = (w["x0"] + w["x1"]) / 2.0
#     for col in columns:
#         if col.left <= x_center < col.right:
#             return col.label
#     return None


# # -----------------------------
# # Header scoring (Description anchor)
# # -----------------------------
# def is_header_candidate_generic(line_words: List[dict]) -> bool:
#     """Generic header heuristic (used as a fallback or for 'new header' detection)."""
#     txt = join_words(line_words)
#     if not txt:
#         return False
#     tokens = [w["text"] for w in line_words]
#     alpha = sum(any(ch.isalpha() for ch in t) for t in tokens)
#     num = sum(looks_numeric(t) for t in tokens)

#     if alpha < 2:
#         return False
#     if num > alpha:
#         return False
#     if len(tokens) > 25:
#         return False
#     return True


# def score_header_line_description_anchor(line_words: List[dict], companion_min_hits: int = 1) -> float:
#     """
#     Score header lines using:
#     - MUST contain a "description" synonym (can be inside a phrase)
#     - Must contain at least `companion_min_hits` companion terms (qty/pcs/unit/weight/etc.)
#       (to avoid latching onto random "description" text blocks)
#     """
#     txt = join_words(line_words)
#     if not txt:
#         return -1

#     if not contains_any(txt, DESCRIPTION_SYNONYMS):
#         return -1

#     tnorm = normalize_text(txt)
#     companion_hits = sum(1 for s in TABLE_COMPANION_SYNONYMS if normalize_text(s) in tnorm)
#     if companion_hits < companion_min_hits:
#         return -1

#     tokens = [w["text"] for w in line_words]
#     alpha = sum(any(ch.isalpha() for ch in t) for t in tokens)
#     numeric = sum(looks_numeric(t) for t in tokens)

#     score = 10.0 + companion_hits
#     score += 0.4 * alpha
#     score -= 0.7 * numeric
#     score -= 0.05 * len(tokens)
#     return score


# def find_best_header_line(lines: List[List[dict]], companion_min_hits: int = 1) -> Optional[List[dict]]:
#     best_ln = None
#     best_score = -1
#     for ln in lines:
#         s = score_header_line_description_anchor(ln, companion_min_hits=companion_min_hits)
#         if s > best_score:
#             best_score = s
#             best_ln = ln
#     return best_ln


# # -----------------------------
# # Table detection & extraction
# # -----------------------------
# def detect_tables_on_page(
#     page,
#     y_tol: float,
#     gap_threshold: float,
#     companion_min_hits: int,
# ) -> List[TableSpec]:
#     """
#     Detect potentially multiple tables on a page.
#     Strategy:
#     - Find all lines with a positive description-anchor score
#     - Convert each into a TableSpec
#     - Deduplicate near-identical header y-positions
#     """
#     words = page.extract_words(keep_blank_chars=False, use_text_flow=True)
#     if not words:
#         return []

#     lines = group_words_into_lines(words, y_tol=y_tol)

#     candidates: List[Tuple[float, List[dict]]] = []
#     for ln in lines:
#         sc = score_header_line_description_anchor(ln, companion_min_hits=companion_min_hits)
#         if sc > 0:
#             candidates.append((sc, ln))

#     # Sort by score desc, then by y position
#     candidates.sort(key=lambda t: (-t[0], t[1][0]["top"]))

#     tables: List[TableSpec] = []
#     for idx, (sc, header_ln) in enumerate(candidates):
#         header_cells = split_header_into_cells(header_ln, gap_threshold=gap_threshold)
#         if len(header_cells) < 3:
#             continue
#         cols = build_columns_from_header_cells(header_cells, page.width)
#         if len(cols) < 3:
#             continue

#         header_top = min(w["top"] for w in header_ln)
#         header_bottom = max(w["bottom"] for w in header_ln)
#         header_text = join_words(header_ln)

#         table_id = f"p{page.page_number}_t{idx+1}"

#         tables.append(
#             TableSpec(
#                 table_id=table_id,
#                 page_number=page.page_number,
#                 header_top=header_top,
#                 header_bottom=header_bottom,
#                 header_text=header_text,
#                 columns=cols,
#             )
#         )

#     # Deduplicate by header y-band (keep the one with more columns)
#     tables_sorted = sorted(tables, key=lambda t: t.header_top)
#     deduped: List[TableSpec] = []
#     for t in tables_sorted:
#         if not deduped:
#             deduped.append(t)
#             continue
#         prev = deduped[-1]
#         if abs(t.header_top - prev.header_top) <= 4.0:
#             if len(t.columns) > len(prev.columns):
#                 deduped[-1] = t
#         else:
#             deduped.append(t)

#     return deduped


# def line_is_end_marker(line_text: str) -> bool:
#     """End-of-table markers (totals + structural section headers)."""
#     return (
#         contains_any_near_start(line_text, TOTAL_SYNONYMS, max_chars=35)
#         or contains_any_near_start(line_text, STRUCTURAL_END_SYNONYMS, max_chars=40)
#     )


# def line_looks_like_new_table_header(line_words: List[dict], companion_min_hits: int) -> bool:
#     """
#     Detect a new header below current table (multi-table pages).
#     We reuse the description-anchor scoring (or generic header) for robustness.
#     """
#     sc = score_header_line_description_anchor(line_words, companion_min_hits=companion_min_hits)
#     if sc > 0:
#         return True
#     # fallback generic header heuristic (sometimes description isn't repeated in second table)
#     return is_header_candidate_generic(line_words)


# def is_row_like(row: Dict[str, str], desc_cols: List[str]) -> bool:
#     """
#     Accepts 1-row tables:
#     A row is "row-like" if description is present AND (another col has content OR desc is substantial).
#     """
#     desc_val = " ".join((row.get(c, "") or "").strip() for c in desc_cols).strip()
#     if not desc_val:
#         return False

#     other_has = any((k not in desc_cols) and str(v).strip() for k, v in row.items())
#     if other_has:
#         return True

#     # If description-only, accept if it looks meaningful (avoid accidental header/labels)
#     return len(desc_val) >= 12


# def extract_rows_for_table(
#     page,
#     table: TableSpec,
#     y_tol: float,
#     companion_min_hits: int,
#     max_empty_streak: int,
# ) -> List[Dict[str, str]]:
#     """
#     Extract rows under a specific table header using column bounds.
#     End detection:
#     1) totals/structural markers
#     2) new header appears
#     3) empty/invalid streak fallback
#     """
#     words = page.extract_words(keep_blank_chars=False, use_text_flow=True)
#     if not words:
#         return []

#     body_words = [w for w in words if w["top"] > table.header_bottom + 2.0]
#     if not body_words:
#         return []

#     lines = group_words_into_lines(body_words, y_tol=y_tol)

#     # Identify which detected column label(s) correspond to "description"
#     desc_cols = [c.label for c in table.columns if contains_any(c.label, DESCRIPTION_SYNONYMS)]
#     if not desc_cols:
#         # As a fallback, try to find any wide column whose label contains "desc" etc.
#         desc_cols = [c.label for c in table.columns if "desc" in normalize_text(c.label)]
#     if not desc_cols:
#         # If still not found, we can still extract, but row-like checks become weaker.
#         desc_cols = [table.columns[0].label]

#     rows: List[Dict[str, str]] = []
#     last_row: Optional[Dict[str, str]] = None
#     empty_streak = 0

#     for ln in lines:
#         txt = join_words(ln)
#         if not txt:
#             empty_streak += 1
#             if empty_streak >= max_empty_streak:
#                 break
#             continue

#         # 1) totals / structural markers
#         if line_is_end_marker(txt):
#             break

#         # 2) a new header begins (multi-table pages)
#         if line_looks_like_new_table_header(ln, companion_min_hits=companion_min_hits):
#             # avoid breaking too early on the first body line that happens to look header-ish
#             # only break if we've already captured at least one row-like row
#             if any(is_row_like(r, desc_cols) for r in rows):
#                 break

#         # Assign words to columns
#         buckets: Dict[str, List[str]] = {c.label: [] for c in table.columns}
#         for w in ln:
#             col_label = column_for_word(w, table.columns)
#             if col_label:
#                 buckets[col_label].append(w["text"])

#         row = {lab: " ".join(vals).strip() for lab, vals in buckets.items()}

#         # Row continuation: if this line only fills a single column, append to previous row
#         non_empty_cols = [k for k, v in row.items() if v]
#         if last_row is not None and len(non_empty_cols) == 1:
#             only_col = non_empty_cols[0]
#             last_row[only_col] = (last_row.get(only_col, "") + " " + row[only_col]).strip()
#             empty_streak = 0
#             continue

#         # Validate row-like (works for 1-row tables)
#         if is_row_like(row, desc_cols):
#             rows.append(row)
#             last_row = row
#             empty_streak = 0
#         else:
#             # Not a usable row → count toward empty streak
#             empty_streak += 1
#             if empty_streak >= max_empty_streak:
#                 break

#     return rows


# # -----------------------------
# # Column matching (user selection)
# # -----------------------------
# def resolve_selected_columns(detected_labels: List[str], user_selected: List[str]) -> List[str]:
#     """
#     Resolve user-selected labels against detected labels:
#     - exact normalized match
#     - else substring match (either direction)
#     Returns detected labels in user-selected order (deduped).
#     """
#     detected_norm_map = {normalize_text(lab): lab for lab in detected_labels}
#     resolved: List[str] = []

#     for want in user_selected:
#         wnorm = normalize_text(want)

#         if wnorm in detected_norm_map:
#             resolved.append(detected_norm_map[wnorm])
#             continue

#         best = None
#         for dlab in detected_labels:
#             dnorm = normalize_text(dlab)
#             if wnorm in dnorm or dnorm in wnorm:
#                 best = dlab
#                 break
#         if best:
#             resolved.append(best)

#     # Deduplicate preserve order
#     out, seen = [], set()
#     for x in resolved:
#         if x not in seen:
#             out.append(x)
#             seen.add(x)
#     return out


# # -----------------------------
# # PDF processing (Streamlit)
# # -----------------------------
# @st.cache_data(show_spinner=False)
# def analyze_pdf_tables(
#     pdf_bytes: bytes,
#     y_tol: float,
#     gap_threshold: float,
#     companion_min_hits: int,
# ) -> List[TableSpec]:
#     """Scan all pages and return detected tables specs (no row extraction yet)."""
#     tables_all: List[TableSpec] = []
#     with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
#         for page in pdf.pages:
#             tables = detect_tables_on_page(
#                 page,
#                 y_tol=y_tol,
#                 gap_threshold=gap_threshold,
#                 companion_min_hits=companion_min_hits,
#             )
#             tables_all.extend(tables)
#     return tables_all


# def extract_selected_columns_to_df(
#     pdf_bytes: bytes,
#     selected_table_ids: List[str],
#     selected_columns_raw: List[str],
#     y_tol: float,
#     gap_threshold: float,
#     companion_min_hits: int,
#     max_empty_streak: int,
# ) -> Tuple[pd.DataFrame, List[str]]:
#     """
#     Extract selected raw columns for selected table(s).
#     Returns (dataframe_without_headers, effective_columns_used).
#     """
#     # First: analyze tables (fresh or cached)
#     tables = analyze_pdf_tables(pdf_bytes, y_tol, gap_threshold, companion_min_hits)
#     table_map = {t.table_id: t for t in tables}
#     chosen_specs = [table_map[t] for t in selected_table_ids if t in table_map]

#     if not chosen_specs:
#         return pd.DataFrame(), []

#     # We'll pick effective columns based on the FIRST selected table's detected labels
#     detected_labels = [c.label for c in chosen_specs[0].columns]
#     effective_cols = resolve_selected_columns(detected_labels, selected_columns_raw)

#     if not effective_cols:
#         return pd.DataFrame(), []

#     extracted_rows_matrix: List[List[str]] = []

#     with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
#         for spec in chosen_specs:
#             page = pdf.pages[spec.page_number - 1]
#             rows = extract_rows_for_table(
#                 page,
#                 spec,
#                 y_tol=y_tol,
#                 companion_min_hits=companion_min_hits,
#                 max_empty_streak=max_empty_streak,
#             )

#             # Convert each row dict -> list in effective column order
#             for r in rows:
#                 extracted_rows_matrix.append([r.get(col, "") for col in effective_cols])

#     df = pd.DataFrame(extracted_rows_matrix)
#     return df, effective_cols


# def df_to_excel_bytes_no_headers(df: pd.DataFrame) -> bytes:
#     """Export dataframe to Excel bytes without headers."""
#     output = io.BytesIO()
#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         df.to_excel(writer, index=False, header=False, sheet_name="Extracted")
#     return output.getvalue()


# # -----------------------------
# # Streamlit UI
# # -----------------------------
# st.set_page_config(page_title="Packing List Extractor", layout="wide")

# st.title("Packing List Extractor (Raw Column Selection → Excel without labels)")

# with st.expander("How this works", expanded=False):
#     st.markdown(
#         """
# - Upload a packing list PDF.
# - The app detects table headers using a **Description anchor** (multilingual) + a small “table-likeness” check.
# - Columns are derived by **X-coordinate boundaries from the header**.
# - Rows are extracted by **Y clustering**.
# - You choose **raw columns** (exact header labels) to export.
# - The Excel output contains **only the extracted content** (no header row).
#         """
#     )

# uploaded = st.file_uploader("Upload PDF", type=["pdf"])

# colA, colB, colC, colD = st.columns(4)
# with colA:
#     y_tol = st.slider("Y tolerance (row grouping)", 1.0, 8.0, 3.0, 0.5)
# with colB:
#     gap_threshold = st.slider("Header gap threshold (column split)", 10.0, 40.0, 18.0, 1.0)
# with colC:
#     companion_min_hits = st.slider("Min companion hits in header", 0, 5, 1, 1,
#                                    help="Higher reduces false positives; 1 is usually a good default.")
# with colD:
#     max_empty_streak = st.slider("Empty/invalid streak to stop table", 2, 15, 6, 1,
#                                  help="If table ends silently, we stop after this many non-row lines.")

# if not uploaded:
#     st.info("Upload a PDF to begin.")
#     st.stop()

# pdf_bytes = uploaded.read()

# # Detect tables
# with st.spinner("Scanning PDF for tables..."):
#     tables = analyze_pdf_tables(pdf_bytes, y_tol, gap_threshold, companion_min_hits)

# if not tables:
#     st.warning("No tables detected using the Description anchor. Try lowering 'Min companion hits' or adjusting tolerances.")
#     st.stop()

# # Present detected tables
# st.subheader("Detected tables")
# table_rows = []
# for t in tables:
#     detected_labels = [c.label for c in t.columns]
#     table_rows.append(
#         {
#             "Table ID": t.table_id,
#             "Page": t.page_number,
#             "Header (detected line)": t.header_text,
#             "Columns (raw labels)": " | ".join(detected_labels),
#             "#Cols": len(detected_labels),
#         }
#     )
# tables_df = pd.DataFrame(table_rows)
# st.dataframe(tables_df, use_container_width=True, hide_index=True)

# # Select tables
# table_id_options = [t.table_id for t in tables]
# default_selection = table_id_options[:1]  # default: first detected table
# selected_table_ids = st.multiselect(
#     "Select table(s) to extract",
#     options=table_id_options,
#     default=default_selection,
#     help="If the PDF has multiple tables, select the ones you want.",
# )

# if not selected_table_ids:
#     st.warning("Select at least one table.")
#     st.stop()

# # Determine available columns from the first selected table
# table_map = {t.table_id: t for t in tables}
# first_table = table_map[selected_table_ids[0]]
# available_columns = [c.label for c in first_table.columns]

# st.subheader("Choose raw columns to export")
# selected_columns = st.multiselect(
#     "Raw columns (from the first selected table)",
#     options=available_columns,
#     default=[lab for lab in available_columns if contains_any(lab, DESCRIPTION_SYNONYMS)] or available_columns[:1],
#     help="These must match the table header labels. Matching is case-insensitive and accent-insensitive.",
# )

# extract_btn = st.button("Extract to Excel", type="primary")

# if extract_btn:
#     with st.spinner("Extracting rows (coordinate-based)..."):
#         df, effective_cols = extract_selected_columns_to_df(
#             pdf_bytes=pdf_bytes,
#             selected_table_ids=selected_table_ids,
#             selected_columns_raw=selected_columns,
#             y_tol=y_tol,
#             gap_threshold=gap_threshold,
#             companion_min_hits=companion_min_hits,
#             max_empty_streak=max_empty_streak,
#         )

#     if df.empty:
#         st.warning(
#             "Extraction returned no rows. Possible causes:\n"
#             "- The selected table is a blank template (no filled item rows)\n"
#             "- The selected columns don't exist exactly in the chosen tables\n"
#             "- Tolerances need adjustment (try increasing Y tolerance slightly)\n"
#             "- 'Min companion hits' too strict (try lowering)"
#         )
#         st.stop()

#     st.success(f"Extracted {len(df)} row(s). (Handles 1-row tables.)")

#     st.markdown("**Preview (first 50 rows)**")
#     st.dataframe(df.head(50), use_container_width=True, hide_index=True)

#     excel_bytes = df_to_excel_bytes_no_headers(df)

#     st.download_button(
#         label="Download Excel (no headers)",
#         data=excel_bytes,
#         file_name="packing_list_extracted.xlsx",
#         mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#     )

#     with st.expander("Debug details", expanded=False):
#         st.write("Effective columns used (resolved against detected header labels):")
#         st.write(effective_cols)
#         st.write("Tip: If you selected multiple tables and their headers differ,")
#         st.write("consider extracting one table type at a time, or extend the app to map per-table columns.")





# # 2 app.py
# """
# Packing List Extractor (No Agent) - User-provided header keywords

# Key changes vs previous version:
# - No "detected groups" UI
# - User inputs header keywords (comma-separated). Any line that matches enough keywords becomes a header.
# - Extracts ALL tables across ALL pages that match the header rule.
# - After extraction, user selects columns to export.
# - Optional expected total rows: we validate extracted vs expected.

# Install:
#   pip install streamlit pdfplumber pandas openpyxl

# Run:
#   streamlit run app.py
# """

# import io
# import re
# import unicodedata
# from dataclasses import dataclass
# from typing import Dict, List, Optional, Tuple

# import pdfplumber
# import pandas as pd
# import streamlit as st


# # -----------------------------
# # Text normalization helpers
# # -----------------------------
# def normalize_text(s: str) -> str:
#     s = (s or "").strip()
#     s = unicodedata.normalize("NFKD", s)
#     s = "".join(ch for ch in s if not unicodedata.combining(ch))
#     return s.lower()


# def looks_numeric(s: str) -> bool:
#     s = (s or "").strip().replace(",", "")
#     return bool(re.match(r"^\d+(\.\d+)?$", s))


# # -----------------------------
# # Layout helpers
# # -----------------------------
# def join_words(line_words: List[dict]) -> str:
#     return " ".join(w["text"] for w in line_words).strip()


# def group_words_into_lines(words: List[dict], y_tol: float = 3.0) -> List[List[dict]]:
#     """Cluster words into visual lines using y-position tolerance."""
#     if not words:
#         return []
#     words_sorted = sorted(words, key=lambda w: (w["top"], w["x0"]))
#     lines: List[List[dict]] = []
#     for w in words_sorted:
#         if not lines:
#             lines.append([w])
#             continue
#         last = lines[-1]
#         if abs(w["top"] - last[0]["top"]) <= y_tol:
#             last.append(w)
#         else:
#             lines.append([w])
#     for ln in lines:
#         ln.sort(key=lambda w: w["x0"])
#     return lines


# def split_header_into_cells(line_words: List[dict], gap_threshold: float = 18.0) -> List[List[dict]]:
#     """
#     Split a header line into cells by detecting large x-gaps.
#     More gaps => more columns.
#     """
#     if not line_words:
#         return []
#     cells: List[List[dict]] = []
#     current = [line_words[0]]
#     for prev, w in zip(line_words, line_words[1:]):
#         gap = w["x0"] - prev["x1"]
#         if gap >= gap_threshold:
#             cells.append(current)
#             current = [w]
#         else:
#             current.append(w)
#     cells.append(current)
#     return cells


# # -----------------------------
# # Structures
# # -----------------------------
# @dataclass
# class ColumnSpec:
#     label: str
#     left: float
#     right: float


# @dataclass
# class TableSpec:
#     table_id: str
#     page_number: int
#     header_top: float
#     header_bottom: float
#     header_text: str
#     columns: List[ColumnSpec]


# # -----------------------------
# # Header matching using user keywords
# # -----------------------------
# def keyword_hits(text: str, keywords: List[str]) -> int:
#     """
#     Count how many keywords appear in text.
#     Matching is 'normalized substring contains' (accent/case-insensitive).
#     """
#     t = normalize_text(text)
#     hits = 0
#     for kw in keywords:
#         k = normalize_text(kw)
#         if not k:
#             continue
#         if k in t:
#             hits += 1
#     return hits


# def line_is_plausible_header_shape(line_words: List[dict]) -> bool:
#     """
#     Lightweight structural heuristic to avoid picking random paragraphs as headers.
#     """
#     txt = join_words(line_words)
#     if not txt:
#         return False

#     tokens = [w["text"] for w in line_words]
#     alpha = sum(any(ch.isalpha() for ch in t) for t in tokens)
#     num = sum(looks_numeric(t) for t in tokens)

#     # Header should have some words
#     if alpha < 2:
#         return False
#     # Avoid mostly numeric lines
#     if num > alpha:
#         return False
#     # Avoid long paragraphs
#     if len(tokens) > 30:
#         return False

#     return True


# def build_columns_from_header_cells(header_cells: List[List[dict]], page_width: float) -> List[ColumnSpec]:
#     """
#     Convert header cells into column boundaries by using cell x-centers.
#     """
#     cell_infos = []
#     for cell in header_cells:
#         x0 = min(w["x0"] for w in cell)
#         x1 = max(w["x1"] for w in cell)
#         label = join_words(cell)
#         center = (x0 + x1) / 2.0
#         cell_infos.append((label, center))

#     cell_infos.sort(key=lambda t: t[1])
#     if len(cell_infos) < 2:
#         return []

#     centers = [c for _, c in cell_infos]
#     labels = [lab for lab, _ in cell_infos]

#     cols: List[ColumnSpec] = []
#     for i, lab in enumerate(labels):
#         if i == 0:
#             left = 0.0
#             right = (centers[i] + centers[i + 1]) / 2.0
#         elif i == len(labels) - 1:
#             left = (centers[i - 1] + centers[i]) / 2.0
#             right = page_width
#         else:
#             left = (centers[i - 1] + centers[i]) / 2.0
#             right = (centers[i] + centers[i + 1]) / 2.0
#         cols.append(ColumnSpec(label=lab, left=left, right=right))
#     return cols


# def detect_tables_on_page_by_user_headers(
#     page,
#     header_keywords: List[str],
#     min_keyword_hits: int,
#     y_tol: float,
#     gap_threshold: float,
#     min_cols: int,
# ) -> List[TableSpec]:
#     """
#     Detect tables by scanning lines and selecting lines that contain enough user keywords.
#     """
#     words = page.extract_words(keep_blank_chars=False, use_text_flow=True)
#     if not words:
#         return []

#     lines = group_words_into_lines(words, y_tol=y_tol)
#     tables: List[TableSpec] = []
#     idx = 1

#     for ln in lines:
#         if not line_is_plausible_header_shape(ln):
#             continue

#         header_text = join_words(ln)
#         hits = keyword_hits(header_text, header_keywords)
#         if hits < min_keyword_hits:
#             continue

#         header_cells = split_header_into_cells(ln, gap_threshold=gap_threshold)
#         if len(header_cells) < min_cols:
#             continue

#         columns = build_columns_from_header_cells(header_cells, page.width)
#         if len(columns) < min_cols:
#             continue

#         header_top = min(w["top"] for w in ln)
#         header_bottom = max(w["bottom"] for w in ln)

#         tables.append(
#             TableSpec(
#                 table_id=f"p{page.page_number}_t{idx}",
#                 page_number=page.page_number,
#                 header_top=header_top,
#                 header_bottom=header_bottom,
#                 header_text=header_text,
#                 columns=columns,
#             )
#         )
#         idx += 1

#     # Deduplicate by header y-band (keep the one with more columns)
#     tables.sort(key=lambda t: t.header_top)
#     deduped: List[TableSpec] = []
#     for t in tables:
#         if not deduped:
#             deduped.append(t)
#             continue
#         prev = deduped[-1]
#         if abs(t.header_top - prev.header_top) <= 4.0:
#             if len(t.columns) > len(prev.columns):
#                 deduped[-1] = t
#         else:
#             deduped.append(t)

#     return deduped


# # -----------------------------
# # Extraction
# # -----------------------------
# def column_for_word(w: dict, columns: List[ColumnSpec]) -> Optional[str]:
#     x_center = (w["x0"] + w["x1"]) / 2.0
#     for col in columns:
#         if col.left <= x_center < col.right:
#             return col.label
#     return None


# def extract_rows_for_table(
#     page,
#     table: TableSpec,
#     y_tol: float,
#     max_empty_streak: int,
# ) -> List[Dict[str, str]]:
#     """
#     Extract rows under the table header by bucketing words into column x-ranges.
#     Handles 1-row tables (no min row rule).
#     """
#     words = page.extract_words(keep_blank_chars=False, use_text_flow=True)
#     if not words:
#         return []

#     body_words = [w for w in words if w["top"] > table.header_bottom + 2.0]
#     if not body_words:
#         return []

#     lines = group_words_into_lines(body_words, y_tol=y_tol)

#     rows: List[Dict[str, str]] = []
#     last_row = None
#     empty_streak = 0

#     for ln in lines:
#         txt = join_words(ln)
#         if not txt:
#             empty_streak += 1
#             if empty_streak >= max_empty_streak:
#                 break
#             continue

#         # Conservative end markers (you can expand multilingual totals later if desired)
#         tnorm = normalize_text(txt)
#         if tnorm.startswith("total") or tnorm.startswith("subtotal") or tnorm.startswith("grand total"):
#             break

#         buckets: Dict[str, List[str]] = {c.label: [] for c in table.columns}
#         for w in ln:
#             col_label = column_for_word(w, table.columns)
#             if col_label:
#                 buckets[col_label].append(w["text"])

#         row = {lab: " ".join(vals).strip() for lab, vals in buckets.items()}
#         non_empty_cols = [k for k, v in row.items() if v]

#         # Continuation line: if only one column has content, append to previous row.
#         if last_row is not None and len(non_empty_cols) == 1:
#             only_col = non_empty_cols[0]
#             last_row[only_col] = (last_row.get(only_col, "") + " " + row[only_col]).strip()
#             empty_streak = 0
#             continue

#         # Accept row if any column has content (supports 1-row tables)
#         if any(v for v in row.values()):
#             rows.append(row)
#             last_row = row
#             empty_streak = 0
#         else:
#             empty_streak += 1
#             if empty_streak >= max_empty_streak:
#                 break

#     return rows


# # -----------------------------
# # End-to-end processing
# # -----------------------------
# @st.cache_data(show_spinner=False)
# def extract_all_matching_tables(
#     pdf_bytes: bytes,
#     header_keywords: List[str],
#     min_keyword_hits: int,
#     y_tol: float,
#     gap_threshold: float,
#     min_cols: int,
#     max_empty_streak: int,
# ) -> Tuple[pd.DataFrame, List[str], List[TableSpec]]:
#     """
#     Detect tables across all pages using user keywords.
#     Extract all rows from all matching tables and concatenate into one DataFrame.

#     Output DataFrame columns = columns from the FIRST matching table.
#     (If later tables differ slightly, missing columns are filled blank and extras ignored.)
#     """
#     all_tables: List[TableSpec] = []
#     extracted_rows: List[Dict[str, str]] = []
#     master_columns: Optional[List[str]] = None

#     with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
#         for page in pdf.pages:
#             tables = detect_tables_on_page_by_user_headers(
#                 page=page,
#                 header_keywords=header_keywords,
#                 min_keyword_hits=min_keyword_hits,
#                 y_tol=y_tol,
#                 gap_threshold=gap_threshold,
#                 min_cols=min_cols,
#             )
#             all_tables.extend(tables)

#             for t in tables:
#                 rows = extract_rows_for_table(page, t, y_tol=y_tol, max_empty_streak=max_empty_streak)
#                 if not rows:
#                     continue

#                 if master_columns is None:
#                     master_columns = [c.label for c in t.columns]

#                 # Ensure row dict has master columns
#                 for r in rows:
#                     extracted_rows.append({col: r.get(col, "") for col in master_columns})

#     if master_columns is None:
#         return pd.DataFrame(), [], all_tables

#     df = pd.DataFrame(extracted_rows)
#     # Ensure all master columns exist even if df is empty-ish
#     for c in master_columns:
#         if c not in df.columns:
#             df[c] = ""
#     df = df[master_columns]
#     return df, master_columns, all_tables


# def df_to_excel_bytes(df: pd.DataFrame, include_headers: bool) -> bytes:
#     output = io.BytesIO()
#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         df.to_excel(writer, index=False, header=include_headers, sheet_name="Extracted")
#     return output.getvalue()


# # -----------------------------
# # Streamlit UI
# # -----------------------------
# st.set_page_config(page_title="Packing List Extractor (Header Input)", layout="wide")
# st.title("Packing List Extractor (No Agent) — User Header Input → Column Selection → Excel")

# uploaded = st.file_uploader("Upload PDF", type=["pdf"])
# if not uploaded:
#     st.info("Upload a PDF to begin.")
#     st.stop()

# pdf_bytes = uploaded.read()

# st.subheader("1) Tell the app what headers to look for")
# header_str = st.text_input(
#     "Header keywords (comma-separated)",
#     value="description, qty, unit",
#     help=(
#         "Type the words/phrases that appear in the TABLE HEADER. "
#         "Example: 'description, quantity, unit' or 'marks, description of goods, gross weight'. "
#         "Matching is case/accents-insensitive and uses substring contains."
#     ),
# )

# header_keywords = [h.strip() for h in header_str.split(",") if h.strip()]

# c1, c2, c3, c4, c5 = st.columns(5)
# with c1:
#     min_keyword_hits = st.slider(
#         "Min keyword hits (in same header line)",
#         1, max(1, len(header_keywords)) if header_keywords else 1,
#         min(2, len(header_keywords)) if len(header_keywords) >= 2 else 1,
#         1,
#         help="How many of your keywords must appear in a single line for that line to be treated as a table header."
#     )
# with c2:
#     y_tol = st.slider("Y tolerance (row grouping)", 1.0, 8.0, 3.5, 0.5)
# with c3:
#     gap_threshold = st.slider("Header gap threshold (column split)", 10.0, 40.0, 18.0, 1.0)
# with c4:
#     min_cols = st.slider("Minimum columns to accept as a table", 2, 20, 3, 1)
# with c5:
#     max_empty_streak = st.slider("Empty/invalid streak to stop table", 2, 15, 6, 1)

# st.subheader("2) Optional validation")
# expected_rows = st.number_input(
#     "Expected TOTAL number of rows (optional)",
#     min_value=0,
#     value=0,
#     step=1,
#     help="If you know how many item rows should be extracted in total across all pages, enter it here. 0 disables the check."
# )

# run = st.button("Run extraction", type="primary")

# if run:
#     if not header_keywords:
#         st.error("Please enter at least one header keyword.")
#         st.stop()

#     with st.spinner("Detecting and extracting tables across all pages..."):
#         df_full, master_cols, found_tables = extract_all_matching_tables(
#             pdf_bytes=pdf_bytes,
#             header_keywords=header_keywords,
#             min_keyword_hits=min_keyword_hits,
#             y_tol=y_tol,
#             gap_threshold=gap_threshold,
#             min_cols=min_cols,
#             max_empty_streak=max_empty_streak,
#         )

#     if df_full.empty:
#         st.warning(
#             "No rows extracted.\n\n"
#             "Try:\n"
#             "- Lower 'Min keyword hits'\n"
#             "- Increase 'Y tolerance'\n"
#             "- Lower 'Minimum columns'\n"
#             "- Make sure your keywords match the header wording (e.g., 'description of goods' instead of 'description')\n"
#             "- If the PDF is scanned/non-selectable, you’ll need OCR fallback (we can add that next)."
#         )
#         st.stop()

#     st.success(f"Extracted {len(df_full)} row(s) from {len(found_tables)} detected table(s) across all pages.")

#     if expected_rows and expected_rows > 0:
#         if len(df_full) == expected_rows:
#             st.info(f"Row count check ✅ Extracted {len(df_full)} rows matches expected {expected_rows}.")
#         else:
#             delta = len(df_full) - expected_rows
#             st.warning(
#                 f"Row count check ⚠️ Extracted {len(df_full)} rows, expected {expected_rows} "
#                 f"({delta:+d}).\n"
#                 "This may mean a table was missed or the extractor stopped early/late."
#             )

#     st.subheader("3) Choose columns to export")
#     selected_cols = st.multiselect(
#         "Select columns",
#         options=list(df_full.columns),
#         default=list(df_full.columns),
#         help="These are the raw header labels detected from the first matching table."
#     )

#     include_headers = st.checkbox(
#         "Include header row in Excel",
#         value=False,
#         help="Leave OFF to export raw content only (no labels)."
#     )

#     preview_n = st.slider("Preview rows", 10, 100, 30, 10)
#     st.dataframe(df_full[selected_cols].head(preview_n), use_container_width=True)

#     excel_bytes = df_to_excel_bytes(df_full[selected_cols], include_headers=include_headers)
#     st.download_button(
#         "Download Excel",
#         data=excel_bytes,
#         file_name="packing_list_extracted.xlsx",
#         mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#     )

#     with st.expander("Debug info (optional)", expanded=False):
#         st.write("Found table headers:")
#         dbg = [{"page": t.page_number, "table_id": t.table_id, "header": t.header_text, "cols": " | ".join([c.label for c in t.columns])}
#                for t in found_tables]
#         st.dataframe(pd.DataFrame(dbg), use_container_width=True, hide_index=True)



# import io
# import re
# import math
# import numpy as np
# import pandas as pd
# import pdfplumber
# import streamlit as st

# # -----------------------------
# # Helpers
# # -----------------------------
# def normalize_text(s: str) -> str:
#     if s is None:
#         return ""
#     s = s.strip().lower()
#     s = re.sub(r"\s+", " ", s)
#     return s

# def looks_numeric(s: str) -> bool:
#     s = (s or "").strip()
#     return bool(re.match(r"^\d+(\.\d+)?$", s))

# def dedupe_sorted(values, tol=2.0):
#     """Deduplicate sorted numeric values with tolerance."""
#     out = []
#     for v in sorted(values):
#         if not out or abs(v - out[-1]) > tol:
#             out.append(v)
#     return out

# def extract_words(page):
#     # Keep it simple and consistent
#     return page.extract_words(
#         keep_blank_chars=False,
#         use_text_flow=False,
#         extra_attrs=["size"]
#     ) or []

# def group_words_by_y(words, y_tol=3.0):
#     """
#     Group words into 'lines' by similar top y.
#     Returns list of groups (each group is list of word dicts).
#     """
#     if not words:
#         return []

#     # sort by y then x
#     words_sorted = sorted(words, key=lambda w: (w["top"], w["x0"]))
#     groups = []
#     current = [words_sorted[0]]
#     current_y = words_sorted[0]["top"]

#     for w in words_sorted[1:]:
#         if abs(w["top"] - current_y) <= y_tol:
#             current.append(w)
#         else:
#             groups.append(current)
#             current = [w]
#             current_y = w["top"]
#     groups.append(current)
#     return groups

# def line_text(group):
#     return " ".join(w["text"] for w in sorted(group, key=lambda w: w["x0"])).strip()

# def find_header_band_by_keywords(page, header_keywords, min_hits=2, y_tol=3.0):
#     """
#     Find a header 'line group' where at least min_hits of the user keywords appear.
#     Returns (header_top, header_bottom, hit_text) or (None, None, None)
#     """
#     words = extract_words(page)
#     groups = group_words_by_y(words, y_tol=y_tol)

#     keywords_norm = [normalize_text(k) for k in header_keywords if normalize_text(k)]
#     if not keywords_norm:
#         return (None, None, None)

#     for g in groups:
#         txt = normalize_text(line_text(g))
#         hits = 0
#         for k in keywords_norm:
#             # keyword containment match (tolerant)
#             if k and k in txt:
#                 hits += 1
#         if hits >= min_hits:
#             top = min(w["top"] for w in g)
#             bottom = max(w["bottom"] for w in g)
#             return (top, bottom, txt)

#     return (None, None, None)

# def vertical_edges_from_rulings(page, header_top, header_bottom, x_tol=2.0):
#     """
#     Infer column boundaries from vertical rulings (lines/rect borders)
#     that cross the header band.
#     Returns sorted list of x edges.
#     """
#     edges = []

#     # lines: vertical if x0 approx x1
#     for ln in getattr(page, "lines", []) or []:
#         if abs(ln["x0"] - ln["x1"]) <= 1.0:
#             x = ln["x0"]
#             top = min(ln["top"], ln["bottom"])
#             bottom = max(ln["top"], ln["bottom"])
#             if top <= header_top + 2 and bottom >= header_bottom - 2:
#                 edges.append(x)

#     # rects: add left/right edges if rect crosses header band
#     for r in getattr(page, "rects", []) or []:
#         x0, x1 = r["x0"], r["x1"]
#         top, bottom = r["top"], r["bottom"]
#         if top <= header_top + 2 and bottom >= header_bottom - 2:
#             edges.extend([x0, x1])

#     if not edges:
#         return []

#     edges = dedupe_sorted(edges, tol=x_tol)

#     # Ensure page bounds included (helps bbox clipping)
#     if edges[0] > 1:
#         edges = [0.0] + edges
#     if edges[-1] < page.width - 1:
#         edges = edges + [page.width]

#     return edges

# def horizontal_edges_for_table(page, left, right, y_start, min_span_ratio=0.60, y_tol=2.0):
#     """
#     Collect horizontal rulings that likely form table row boundaries.
#     We only keep horizontals that span a good portion of table width.
#     Returns sorted list of y edges.
#     """
#     y_edges = []

#     table_width = right - left
#     min_span = table_width * min_span_ratio

#     for ln in getattr(page, "lines", []) or []:
#         # horizontal if y0 approx y1
#         if abs(ln["top"] - ln["bottom"]) <= 1.0:
#             y = ln["top"]
#             x0 = min(ln["x0"], ln["x1"])
#             x1 = max(ln["x0"], ln["x1"])

#             if y >= y_start - 2:
#                 overlap = min(x1, right) - max(x0, left)
#                 if overlap >= min_span:
#                     y_edges.append(y)

#     # rect borders can include horizontals too (top/bottom)
#     for r in getattr(page, "rects", []) or []:
#         x0, x1 = r["x0"], r["x1"]
#         top, bottom = r["top"], r["bottom"]
#         if top >= y_start - 2:
#             overlap = min(x1, right) - max(x0, left)
#             if overlap >= min_span:
#                 y_edges.extend([top, bottom])

#     if not y_edges:
#         return []

#     y_edges = dedupe_sorted(y_edges, tol=y_tol)
#     return y_edges

# def cell_text_from_bbox(page, bbox):
#     """
#     Extract text inside bbox using word positions (robust).
#     bbox = (x0, top, x1, bottom)
#     """
#     x0, top, x1, bottom = bbox
#     cropped = page.within_bbox((x0, top, x1, bottom))
#     words = cropped.extract_words(keep_blank_chars=False, use_text_flow=False) or []
#     # stable left-to-right, top-to-bottom
#     words = sorted(words, key=lambda w: (w["top"], w["x0"]))
#     return " ".join(w["text"] for w in words).strip()

# def build_headers_from_header_rows(page, col_edges, header_y_edges, max_header_rows=2):
#     """
#     Combine multi-row headers:
#     Row1: Gross Weight
#     Row2: KGS
#     => Gross Weight (KGS)
#     """
#     # Use first max_header_rows row bands for header
#     header_rows = []
#     for i in range(min(max_header_rows, len(header_y_edges) - 1)):
#         y0 = header_y_edges[i]
#         y1 = header_y_edges[i + 1]
#         row_cells = []
#         for c in range(len(col_edges) - 1):
#             x0 = col_edges[c]
#             x1 = col_edges[c + 1]
#             row_cells.append(cell_text_from_bbox(page, (x0, y0, x1, y1)))
#         header_rows.append(row_cells)

#     # combine per column
#     headers = []
#     for c in range(len(col_edges) - 1):
#         top_txt = (header_rows[0][c] if len(header_rows) > 0 else "").strip()
#         bot_txt = (header_rows[1][c] if len(header_rows) > 1 else "").strip()

#         # If second row looks like a unit (short, mostly alpha/num), attach it
#         if bot_txt and len(bot_txt) <= 8 and re.match(r"^[A-Za-z0-9/().-]+$", bot_txt.replace(" ", "")):
#             combined = f"{top_txt} ({bot_txt})".strip()
#         else:
#             combined = top_txt or bot_txt

#         combined = combined.strip() or f"COL_{c+1}"
#         headers.append(combined)

#     # Normalize duplicates
#     seen = {}
#     uniq = []
#     for h in headers:
#         base = h
#         if base not in seen:
#             seen[base] = 1
#             uniq.append(base)
#         else:
#             seen[base] += 1
#             uniq.append(f"{base}__{seen[base]}")
#     return uniq

# def forward_fill_merged_cells(df: pd.DataFrame, key_cols_keep_unique=None):
#     """
#     Forward-fill empty cells for columns that are likely merged vertically.
#     We avoid forward-filling obvious row identifiers.
#     """
#     if df.empty:
#         return df

#     key_cols_keep_unique = set(key_cols_keep_unique or [])

#     # Convert empty strings to NaN
#     df = df.copy()
#     df.replace("", np.nan, inplace=True)

#     # Choose columns to forward-fill:
#     # - Not in key_cols_keep_unique
#     # - Not "Description" / "Descriptions" (we generally don't want to ffill descriptions)
#     ffill_cols = []
#     for col in df.columns:
#         coln = normalize_text(col)
#         if col in key_cols_keep_unique:
#             continue
#         if "description" in coln or "descript" in coln:
#             continue
#         if "no" == coln or coln.startswith("no.") or "sl.no" in coln or "slno" in coln:
#             continue
#         ffill_cols.append(col)

#     if ffill_cols:
#         df[ffill_cols] = df[ffill_cols].ffill()

#     # Put NaNs back to ""
#     df = df.fillna("")
#     return df

# # -----------------------------
# # Core extractor
# # -----------------------------
# def extract_tables_rulings_based(
#     pdf_file_bytes: bytes,
#     header_keywords: list[str],
#     min_hits: int = 2,
#     y_tol: float = 3.0,
#     empty_streak_stop: int = 6,
#     min_cols: int = 3,
#     max_header_rows: int = 2,
#     expected_total_rows: int | None = None,
# ):
#     """
#     Extract all tables across all pages that match user header keywords.
#     - Locate header band by keyword hits (user-driven)
#     - Use vertical rulings crossing header band as column edges
#     - Use horizontal rulings for row bands
#     - Build multi-row headers (e.g., Gross Weight + KGS)
#     - Extract body cells by bbox intersection
#     - Stop on empty/invalid streak
#     - Forward-fill merged cells
#     Returns: (df_all, diagnostics)
#     """
#     diagnostics = {
#         "tables_detected": 0,
#         "rows_extracted": 0,
#         "pages_with_tables": [],
#         "warnings": [],
#     }

#     all_rows = []
#     all_headers = None

#     with pdfplumber.open(io.BytesIO(pdf_file_bytes)) as pdf:
#         for page_idx, page in enumerate(pdf.pages, start=1):
#             # 1) find header band
#             ht, hb, hit_txt = find_header_band_by_keywords(
#                 page,
#                 header_keywords=header_keywords,
#                 min_hits=min_hits,
#                 y_tol=y_tol
#             )
#             if ht is None:
#                 continue

#             # 2) find column edges from rulings
#             col_edges = vertical_edges_from_rulings(page, ht, hb)
#             if not col_edges or (len(col_edges) - 1) < min_cols:
#                 diagnostics["warnings"].append(
#                     f"Page {page_idx}: Found header but could not infer enough column edges from rulings."
#                 )
#                 continue

#             left, right = col_edges[0], col_edges[-1]

#             # 3) find row edges from horizontals (starting at header top)
#             y_edges = horizontal_edges_for_table(page, left, right, y_start=ht)
#             if not y_edges or len(y_edges) < 3:
#                 diagnostics["warnings"].append(
#                     f"Page {page_idx}: Found columns but could not infer enough row edges from rulings."
#                 )
#                 continue

#             # Ensure header top included in y_edges
#             # Find closest y edge above ht, but if none, prepend ht
#             if min(y_edges) > ht + 3:
#                 y_edges = [ht] + y_edges
#             else:
#                 # also ensure ht is included if far from nearest
#                 if min(abs(y - ht) for y in y_edges) > 3:
#                     y_edges.append(ht)
#                     y_edges = sorted(dedupe_sorted(y_edges, tol=2.0))

#             # 4) Decide header rows (use first max_header_rows bands after header start)
#             # Find the first y edge >= ht (header start)
#             y_edges = sorted(y_edges)
#             start_i = max(0, next((i for i, y in enumerate(y_edges) if y >= ht - 2), 0))

#             # Build header band edges subset
#             header_band_edges = y_edges[start_i : start_i + (max_header_rows + 1)]
#             if len(header_band_edges) < 2:
#                 continue

#             headers = build_headers_from_header_rows(page, col_edges, header_band_edges, max_header_rows=max_header_rows)

#             # First time: lock headers; later pages: try to align by column count
#             if all_headers is None:
#                 all_headers = headers
#             else:
#                 if len(headers) != len(all_headers):
#                     diagnostics["warnings"].append(
#                         f"Page {page_idx}: Column count changed ({len(headers)} vs {len(all_headers)}). Using current page headers."
#                     )
#                     all_headers = headers

#             # 5) Extract body rows from remaining row bands after header rows
#             body_start_edge_idx = start_i + max_header_rows
#             empty_streak = 0

#             # Keep track for merging multi-line logical rows: new row starts when first column looks numeric-ish
#             last_row = None
#             first_col_name = all_headers[0] if all_headers else headers[0]

#             for r in range(body_start_edge_idx, len(y_edges) - 1):
#                 y0 = y_edges[r]
#                 y1 = y_edges[r + 1]
#                 if y1 <= y0:
#                     continue

#                 row = {}
#                 nonempty = 0

#                 for c in range(len(col_edges) - 1):
#                     x0 = col_edges[c]
#                     x1 = col_edges[c + 1]
#                     txt = cell_text_from_bbox(page, (x0, y0, x1, y1))
#                     txt = re.sub(r"\s+", " ", txt).strip()
#                     row[all_headers[c]] = txt
#                     if txt:
#                         nonempty += 1

#                 # stop rule: too empty
#                 if nonempty <= max(1, math.floor(0.2 * len(all_headers))):
#                     empty_streak += 1
#                     if empty_streak >= empty_streak_stop:
#                         break
#                     continue
#                 else:
#                     empty_streak = 0

#                 # Merge multi-line logical rows:
#                 # If first column isn't numeric and we already have a last_row, treat as continuation
#                 if last_row is not None:
#                     key_val = (row.get(first_col_name) or "").strip()
#                     if key_val and not looks_numeric(key_val):
#                         # Continuation: append cells into last_row where non-empty
#                         appended = False
#                         for k, v in row.items():
#                             if v:
#                                 last_row[k] = (last_row.get(k, "") + " " + v).strip()
#                                 appended = True
#                         if appended:
#                             continue

#                     # If key is empty, also treat as continuation (common with merged first-col)
#                     if not key_val:
#                         appended = False
#                         for k, v in row.items():
#                             if v:
#                                 last_row[k] = (last_row.get(k, "") + " " + v).strip()
#                                 appended = True
#                         if appended:
#                             continue

#                 # New row
#                 all_rows.append(row)
#                 last_row = row

#             diagnostics["tables_detected"] += 1
#             diagnostics["pages_with_tables"].append(page_idx)

#     df = pd.DataFrame(all_rows) if all_rows else pd.DataFrame()

#     # Forward fill merged cells (avoid filling obvious keys / description)
#     # Attempt to detect key column names like "No", "No.", "Sl.No", etc.
#     key_candidates = []
#     for col in df.columns:
#         cn = normalize_text(col)
#         if cn in {"no", "no.", "sl.no", "slno"} or cn.startswith("no"):
#             key_candidates.append(col)
#     df = forward_fill_merged_cells(df, key_cols_keep_unique=key_candidates)

#     diagnostics["rows_extracted"] = len(df)

#     # Validation
#     if expected_total_rows is not None and not df.empty:
#         if len(df) != expected_total_rows:
#             diagnostics["warnings"].append(
#                 f"Row count check: Extracted {len(df)} rows, expected {expected_total_rows} "
#                 f"({len(df)-expected_total_rows:+d}). This may mean early/late stop or multi-line rows."
#             )

#     return df, diagnostics


# # -----------------------------
# # Streamlit UI
# # -----------------------------
# st.set_page_config(page_title="Packing List Table Extractor", layout="wide")
# st.title("📦 Packing List Table Extractor (Rulings/Coordinates-based)")

# st.write(
#     "Upload a PDF, tell the app which **header keywords** to look for, then extract tables by **grid geometry** "
#     "(supports multi-row headers + merged cells)."
# )

# uploaded = st.file_uploader("Upload packing list PDF", type=["pdf"])

# colA, colB, colC = st.columns(3)

# with colA:
#     header_input = st.text_input(
#         "Header keywords (comma-separated)",
#         value="No, Description, Quantité, Packages, Gross Weight, Net Weight, Volume"
#     )
#     min_hits = st.slider("Min keyword hits in same header line", 1, 10, 2)

# with colB:
#     y_tol = st.slider("Y tolerance (row grouping)", 1.0, 10.0, 3.0, 0.5)
#     empty_streak_stop = st.slider("Empty/invalid streak to stop table", 2, 15, 6)

# with colC:
#     min_cols = st.slider("Minimum columns to accept as table", 2, 30, 3)
#     max_header_rows = st.slider("Max header rows to combine", 1, 4, 2)

# expected_total_rows = st.number_input(
#     "Expected TOTAL number of rows (optional validation)",
#     min_value=0,
#     value=0,
#     step=1
# )
# expected_total_rows = int(expected_total_rows) if expected_total_rows > 0 else None

# run = st.button("Run extraction", type="primary", disabled=(uploaded is None))

# if run and uploaded is not None:
#     pdf_bytes = uploaded.read()
#     header_keywords = [h.strip() for h in header_input.split(",") if h.strip()]

#     with st.spinner("Extracting tables..."):
#         df, diag = extract_tables_rulings_based(
#             pdf_file_bytes=pdf_bytes,
#             header_keywords=header_keywords,
#             min_hits=min_hits,
#             y_tol=y_tol,
#             empty_streak_stop=empty_streak_stop,
#             min_cols=min_cols,
#             max_header_rows=max_header_rows,
#             expected_total_rows=expected_total_rows,
#         )

#     st.success(
#         f"Detected {diag['tables_detected']} table(s) across pages {diag['pages_with_tables']} "
#         f"and extracted {diag['rows_extracted']} row(s)."
#     )

#     if diag["warnings"]:
#         for w in diag["warnings"]:
#             st.warning(w)

#     if df.empty:
#         st.error("No rows extracted. Try increasing Y tolerance or lowering min keyword hits.")
#     else:
#         st.subheader("Preview")
#         st.dataframe(df, use_container_width=True)

#         st.subheader("Choose columns to export")
#         selected_cols = st.multiselect(
#             "Columns",
#             options=list(df.columns),
#             default=list(df.columns)
#         )

#         export_df = df[selected_cols].copy() if selected_cols else df.copy()

#         # Write Excel (data only, no extra labels)
#         out = io.BytesIO()
#         with pd.ExcelWriter(out, engine="openpyxl") as writer:
#             export_df.to_excel(writer, index=False, sheet_name="Extracted")
#         out.seek(0)

#         st.download_button(
#             "⬇️ Download Excel",
#             data=out,
#             file_name="extracted_packing_list.xlsx",
#             mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#         )



"""
Packing List Extractor — Streamlit Application (v3)
=====================================================
Uses pdfplumber's table extraction for robust, layout-agnostic parsing.
Works with different PDF formats: numeric IDs, alphanumeric IDs, merged cells.

Workflow: Upload PDF → auto-detect columns → identify items → merge editor → export
"""

import io, re
from typing import List, Tuple

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ═══════════════════════════════════════════════════════════════════════
# PATTERN INFERENCE
# ═══════════════════════════════════════════════════════════════════════

def example_to_regex(example: str) -> str:
    """Convert user example into regex. Handles: SC-01, SC01, 1, ABC-123, etc.
    
    Makes separators (dash, space, dot) optional so SC01 also matches SC-01
    and vice versa, since PDFs often add/remove separators during extraction.
    """
    ex = example.strip()
    if not ex:
        return r"\d+"
    parts, i = [], 0
    while i < len(ex):
        ch = ex[i]
        if ch.isdigit():
            j = i
            while j < len(ex) and ex[j].isdigit():
                j += 1
            parts.append(r"\d+")
            i = j
        elif ch.isalpha():
            j = i
            while j < len(ex) and ex[j].isalpha():
                j += 1
            literal = ex[i:j]
            parts.append(re.escape(literal))
            i = j
        elif ch in " -._/":
            # Make separator optional so SC01 matches SC-01 and vice versa
            parts.append(r"[\s\-._/]*")
            i += 1
        else:
            parts.append(re.escape(ch))
            i += 1
    pattern = "".join(parts)
    # Also inject optional separator between letters and digits if none exists
    # e.g. "SC01" → "SC[\s\-._/]*\d+" so it also matches "SC-01"
    pattern = re.sub(
        r'((?:\[A-Z\][\+]?|[A-Za-z]+))(\\d\+)',
        r'\1[\\s\\-._/]*\2',
        pattern,
    )
    # Deduplicate consecutive optional separators
    pattern = re.sub(r'(\[\\s\\-\._/\]\*){2,}', r'[\\s\\-._/]*', pattern)
    if not re.fullmatch(pattern, ex.strip()):
        pattern = re.sub(r"\d+", r"\\d+", re.escape(ex))
    return pattern


def describe_pattern(example: str) -> str:
    parts = []
    if any(c.isalpha() for c in example):
        parts.append("letters")
    if any(c.isdigit() for c in example):
        parts.append("numbers")
    for ch, nm in [("-", "dash"), (".", "dot"), ("/", "slash")]:
        if ch in example:
            parts.append(nm)
    return " + ".join(parts) if parts else "custom"


# ═══════════════════════════════════════════════════════════════════════
# TABLE-BASED EXTRACTION
# ═══════════════════════════════════════════════════════════════════════

def clean_cell(val) -> str:
    """Clean a table cell value: strip whitespace, normalize newlines."""
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def extract_tables_from_pdf(pdf_bytes: bytes) -> List[List[List[str]]]:
    """Extract all tables from all pages, cleaned."""
    all_rows = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    cleaned = [clean_cell(c) for c in row]
                    all_rows.append(cleaned)
    return all_rows


def identify_item_rows(
    all_rows: List[List[str]], pattern: str
) -> Tuple[List[int], List[List[str]]]:
    """
    Find rows where the first cell matches the item number pattern.
    Returns (header_candidates, data_rows_with_index).
    """
    item_indices = []
    for i, row in enumerate(all_rows):
        if not row:
            continue
        cell0 = row[0].strip()
        # Clean: item numbers sometimes have embedded newlines/spaces
        cell0_clean = re.sub(r"[\s\n]+", "", cell0)
        if re.fullmatch(pattern, cell0_clean):
            item_indices.append(i)
    return item_indices


def detect_header_row(all_rows: List[List[str]], first_item_idx: int) -> List[str]:
    """Try to find a header row just before the first data row."""
    ncols = len(all_rows[first_item_idx]) if first_item_idx < len(all_rows) else 10
    
    # Search backwards for a row with meaningful text
    best_row = None
    for i in range(first_item_idx - 1, max(first_item_idx - 8, -1), -1):
        if i < 0:
            break
        row = all_rows[i]
        non_empty = [c for c in row if c.strip()]
        if len(non_empty) >= 3:
            best_row = row
            break
    
    if best_row:
        headers = [(c.strip() if c.strip() else f"Column {j+1}") 
                   for j, c in enumerate(best_row)]
        # Ensure correct length
        while len(headers) < ncols:
            headers.append(f"Column {len(headers)+1}")
        return headers[:ncols]
    
    # Fallback
    return [f"Column {j+1}" for j in range(ncols)]


def build_dataframe(
    all_rows: List[List[str]],
    item_indices: List[int],
    headers: List[str],
    pattern: str,
) -> pd.DataFrame:
    """Build a DataFrame from the identified item rows."""
    ncols = len(headers)
    records = []
    for idx in item_indices:
        row = all_rows[idx]
        # Pad or truncate to match header count
        padded = (row + [""] * ncols)[:ncols]
        # Clean the item number (remove spaces/newlines)
        padded[0] = re.sub(r"[\s\n]+", "", padded[0])
        records.append(padded)

    df = pd.DataFrame(records, columns=headers)
    return df


# ═══════════════════════════════════════════════════════════════════════
# EXCEL EXPORT
# ═══════════════════════════════════════════════════════════════════════

def try_parse_number(val):
    """Try to convert a string value to a number (int or float). Returns original if not numeric."""
    if val is None:
        return ""
    s = str(val).strip().replace(",", "")
    if not s:
        return ""
    try:
        f = float(s)
        # Keep as float if the original string has a decimal point
        if "." in s:
            return f
        # Otherwise use int for whole numbers
        return int(f)
    except (ValueError, OverflowError):
        return val


def is_numeric_column(series: pd.Series) -> bool:
    """Check if a column is predominantly numeric (>50% of non-empty values)."""
    non_empty = series.astype(str).str.strip().replace("", pd.NA).dropna()
    if len(non_empty) == 0:
        return False
    numeric_count = 0
    for v in non_empty:
        s = str(v).strip().replace(",", "")
        try:
            float(s)
            numeric_count += 1
        except (ValueError, OverflowError):
            pass
    return numeric_count / len(non_empty) > 0.5


def build_excel(df: pd.DataFrame, include_headers: bool = False) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Packing List"
    dfont = Font(name="Arial", size=10)
    num_a = Alignment(horizontal="right", vertical="center")
    txt_a = Alignment(horizontal="left", vertical="center", wrap_text=True)
    bdr = Border(left=Side(style="thin", color="CCCCCC"),
                 right=Side(style="thin", color="CCCCCC"),
                 top=Side(style="thin", color="CCCCCC"),
                 bottom=Side(style="thin", color="CCCCCC"))

    # Detect which columns are numeric
    num_cols = {cn for cn in df.columns if is_numeric_column(df[cn])}

    start = 1
    if include_headers:
        hf = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        hfill = PatternFill("solid", fgColor="2F5496")
        ha = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for ci, cn in enumerate(df.columns, 1):
            c = ws.cell(row=1, column=ci, value=cn)
            c.font, c.fill, c.alignment, c.border = hf, hfill, ha, bdr
        start = 2

    for ri, (_, row) in enumerate(df.iterrows(), start):
        for ci, cn in enumerate(df.columns, 1):
            raw = row[cn]
            if cn in num_cols:
                val = try_parse_number(raw)
            else:
                val = str(raw) if raw is not None else ""
            c = ws.cell(row=ri, column=ci, value=val)
            c.font, c.border = dfont, bdr
            c.alignment = num_a if cn in num_cols else txt_a
            # Apply number format for numeric columns
            if cn in num_cols and isinstance(val, float):
                # Determine decimal places from original string
                s = str(raw).strip().replace(",", "")
                if "." in s:
                    decimals = len(s.split(".")[-1])
                    c.number_format = f'0.{"0" * decimals}'
                else:
                    c.number_format = '0'
            elif cn in num_cols and isinstance(val, int):
                c.number_format = '0'

    for ci, cn in enumerate(df.columns, 1):
        ml = max((len(str(v)) for v in df[cn]), default=8)
        if include_headers:
            ml = max(ml, len(str(cn)))
        ws.column_dimensions[get_column_letter(ci)].width = min(max(ml + 2, 8), 60)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════════
# PDF PREVIEW
# ═══════════════════════════════════════════════════════════════════════

def render_pdf_page_image(pdf_bytes, page_num=0):
    """Render a PDF page as PNG. Uses pdf2image if available, falls back to pdfplumber."""
    # Method 1: pdf2image (more stable, uses poppler directly)
    try:
        from pdf2image import convert_from_bytes
        images = convert_from_bytes(
            pdf_bytes,
            first_page=page_num + 1,
            last_page=page_num + 1,
            dpi=150,
        )
        if images:
            buf = io.BytesIO()
            images[0].save(buf, format="PNG")
            return buf.getvalue()
    except ImportError:
        pass
    except Exception:
        pass

    # Method 2: pdfplumber (can crash on some systems)
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            if page_num < len(pdf.pages):
                img = pdf.pages[page_num].to_image(resolution=150)
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                return buf.getvalue()
    except Exception:
        pass
    return None


def get_pdf_page_count(pdf_bytes):
    """Get total page count without rendering."""
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            return len(pdf.pages)
    except Exception:
        return 1


# ═══════════════════════════════════════════════════════════════════════
# STREAMLIT UI
# ═══════════════════════════════════════════════════════════════════════

def apply_css():
    st.markdown("""<style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&display=swap');
    .stApp { font-family: 'DM Sans', sans-serif; }
    .main-hdr { font-size:2rem; font-weight:700; color:#1a1a2e; letter-spacing:-0.02em; }
    .sub-hdr  { font-size:1rem; color:#6b7280; margin-bottom:1.5rem; }
    .step-hdr { font-size:1.05rem; font-weight:700; color:#1a1a2e;
                padding:0.5rem 0 0.25rem; border-bottom:2px solid #e5e7eb;
                margin-bottom:0.6rem; }
    .sn { display:inline-block; width:26px; height:26px; line-height:26px;
          text-align:center; border-radius:50%; background:#2F5496; color:white;
          font-size:0.8rem; font-weight:700; margin-right:0.4rem; vertical-align:middle; }
    .mc { background:linear-gradient(135deg,#f0f4ff,#e8eeff); border:1px solid #c7d2fe;
          border-radius:10px; padding:1rem; text-align:center; }
    .mv { font-size:1.8rem; font-weight:700; color:#2F5496; }
    .ml { font-size:0.8rem; color:#6b7280; margin-top:0.15rem; }
    .merge-card { background:#fffbeb; border:1px solid #fbbf24; border-radius:8px;
                  padding:0.75rem 1rem; margin-bottom:0.4rem; }
    .stDownloadButton>button { background:#2F5496!important; color:white!important;
        font-weight:600!important; border-radius:8px!important; border:none!important;
        width:100%; }
    .stDownloadButton>button:hover { background:#1e3a6e!important; }
    </style>""", unsafe_allow_html=True)


def step_header(n, title):
    st.markdown(
        f'<div class="step-hdr"><span class="sn">{n}</span>{title}</div>',
        unsafe_allow_html=True,
    )


def metric_card(value, label):
    return (f'<div class="mc"><div class="mv">{value}</div>'
            f'<div class="ml">{label}</div></div>')


def main():
    st.set_page_config(
        page_title="Packing List Extractor", page_icon="📦", layout="wide"
    )
    apply_css()
    st.markdown(
        '<div class="main-hdr">📦 Packing List Extractor</div>', unsafe_allow_html=True
    )
    st.markdown(
        '<div class="sub-hdr">Upload a packing list PDF, review the data, '
        'fix any merged cells, then download a clean Excel file.</div>',
        unsafe_allow_html=True,
    )

    # ── Sidebar ──────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("### ⚙️ Configuration")
        st.divider()
        pdf_file = st.file_uploader("Upload Packing List PDF", type=["pdf"])
        st.divider()
        st.markdown("#### Item Number Format")
        st.caption("Type one example of an item number exactly as it appears in your PDF.")
        example = st.text_input(
            "Example item number",
            value="SC-01",
            placeholder="e.g. SC-01, SC01, 1, ABC-123",
            label_visibility="collapsed",
        )
        if example.strip():
            pattern = example_to_regex(example)
            desc = describe_pattern(example)
            st.success(f"Detected: **{desc}**", icon="✅")
            with st.expander("Technical details"):
                st.code(f"Pattern: {pattern}", language=None)
        else:
            pattern = r"\d+"
        st.divider()
        st.markdown("#### Export Options")
        include_headers = st.toggle("Include column headers", value=False)

    # ── Empty state ──────────────────────────────────────────────────
    if pdf_file is None:
        st.divider()
        c1, c2, c3 = st.columns(3)
        c1.markdown(
            "#### 🔍 Smart Extraction\n"
            "Uses PDF table detection to automatically read any packing list layout."
        )
        c2.markdown(
            "#### 🔗 Merge Cell Editor\n"
            "Fix merged cells — specify the row range and shared value."
        )
        c3.markdown(
            "#### 📊 Flexible Export\n"
            "Pick columns, toggle headers, download clean Excel."
        )
        st.info("👈 Upload a PDF in the sidebar to get started.", icon="📄")
        return

    # ── Extract ──────────────────────────────────────────────────────
    pdf_bytes = pdf_file.read()

    @st.cache_data(show_spinner=False)
    def cached_extract(data, pat):
        all_rows = extract_tables_from_pdf(data)
        item_indices = identify_item_rows(all_rows, pat)
        if not item_indices:
            return None, None, None
        headers = detect_header_row(all_rows, item_indices[0])
        df = build_dataframe(all_rows, item_indices, headers, pat)
        return df, headers, len(all_rows)

    with st.spinner("Extracting tables from PDF…"):
        try:
            df, headers, total_rows = cached_extract(pdf_bytes, pattern)
        except Exception as e:
            st.error(f"Extraction failed: {e}")
            return

    if df is None or df.empty:
        st.error(
            f"No items found matching `{example}`. "
            f"Make sure the example **exactly matches** an item number in your PDF "
            f"(e.g. if items are `SC01` without dash, type `SC01` not `SC-01`)."
        )
        return

    # ── Step 1: Summary ──────────────────────────────────────────────
    step_header(1, "Extraction Results")
    m1, m2, m3 = st.columns(3)
    m1.markdown(metric_card(len(df), "Items found"), unsafe_allow_html=True)
    m2.markdown(metric_card(len(df.columns), "Columns detected"), unsafe_allow_html=True)
    empty_cells = (df.astype(str).apply(lambda x: x.str.strip()) == "").sum().sum()
    m3.markdown(metric_card(empty_cells, "Empty cells"), unsafe_allow_html=True)
    st.markdown("")

    # ── Step 2: Rename Columns ───────────────────────────────────────
    step_header(2, "Edit Column Names")
    st.caption(
        "The column names below were auto-detected from the PDF header. "
        "Edit any name to make it clearer before proceeding."
    )

    # Initialize renamed columns in session state
    if "col_renames" not in st.session_state:
        st.session_state.col_renames = {}

    current_cols = list(df.columns)
    renamed_cols = []

    # Show rename inputs in rows of 3
    cols_per_row = 3
    for batch_start in range(0, len(current_cols), cols_per_row):
        batch = current_cols[batch_start : batch_start + cols_per_row]
        ui_cols = st.columns(len(batch))
        for i, orig in enumerate(batch):
            with ui_cols[i]:
                stored = st.session_state.col_renames.get(orig, orig)
                new_name = st.text_input(
                    f"Col {batch_start + i + 1}",
                    value=stored,
                    key=f"colname_{batch_start + i}",
                    label_visibility="collapsed",
                    placeholder=f"Column {batch_start + i + 1}",
                )
                renamed_cols.append(new_name.strip() or orig)
                st.session_state.col_renames[orig] = new_name.strip() or orig

    # Apply renames - ensure uniqueness
    final_cols = []
    seen = set()
    for c in renamed_cols:
        base = c
        counter = 2
        while c in seen:
            c = f"{base}_{counter}"
            counter += 1
        seen.add(c)
        final_cols.append(c)

    df = df.copy()
    df.columns = final_cols

    st.markdown("")

    # ── Step 3: Merge Cell Editor ────────────────────────────────────
    step_header(3, "Fix Merged Cells")

    st.markdown(
        "If some rows have **blank or incorrect** values due to merged cells "
        "in the PDF, define merge groups here. Select a range of items, "
        "choose which columns to fill, and enter the shared value."
    )

    # PDF reference
    with st.expander("📄 View original PDF for reference", expanded=False):
        total_pages = get_pdf_page_count(pdf_bytes)
        page_sel = st.number_input(
            "Page", min_value=1, max_value=total_pages, value=1, key="pdf_pg"
        ) - 1
        try:
            img = render_pdf_page_image(pdf_bytes, page_sel)
            if img:
                st.image(img, use_container_width=True)
            else:
                st.caption("Could not render PDF preview. You can open the PDF directly for reference.")
        except Exception:
            st.caption("PDF preview unavailable on this system.")

    # Merge groups
    if "merge_groups" not in st.session_state:
        st.session_state.merge_groups = []

    item_nos = list(df.iloc[:, 0])  # first column = item numbers
    all_col_names = list(df.columns)
    mergeable_cols = all_col_names[1:]  # all except item number

    st.markdown("##### ➕ Add a Merge Group")
    with st.container(border=True):
        r1, r2 = st.columns(2)
        with r1:
            from_item = st.selectbox("From item", item_nos, index=0, key="mg_from")
        with r2:
            fi = item_nos.index(from_item) if from_item in item_nos else 0
            to_opts = item_nos[fi:]
            to_item = st.selectbox(
                "To item", to_opts,
                index=min(5, len(to_opts) - 1) if to_opts else 0,
                key="mg_to",
            )

        cols_to_fill = st.multiselect(
            "Which columns to fill?", options=mergeable_cols, key="mg_cols",
        )

        if cols_to_fill:
            vcols = st.columns(len(cols_to_fill))
            mvals = {}
            for i, col in enumerate(cols_to_fill):
                with vcols[i]:
                    mvals[col] = st.text_input(col, key=f"mg_v_{col}", placeholder="Shared value")
        else:
            mvals = {}

        if st.button("✅ Add Merge Group", type="primary", use_container_width=True):
            if from_item and to_item and cols_to_fill:
                si = item_nos.index(from_item)
                ei = item_nos.index(to_item) if to_item in item_nos else si
                non_empty = {c: v for c, v in mvals.items() if v.strip()}
                if non_empty:
                    st.session_state.merge_groups.append({
                        "from": from_item, "to": to_item,
                        "start_idx": si, "end_idx": ei,
                        "columns": cols_to_fill, "values": non_empty,
                    })
                    st.rerun()
                else:
                    st.warning("Enter at least one value to fill.")

    if st.session_state.merge_groups:
        st.markdown("##### Active Merge Groups")
        for i, mg in enumerate(st.session_state.merge_groups):
            vals_str = " · ".join(f"**{c}** = `{v}`" for c, v in mg["values"].items())
            count = mg["end_idx"] - mg["start_idx"] + 1
            gc1, gc2 = st.columns([8, 1])
            with gc1:
                st.markdown(
                    f'<div class="merge-card"><strong>{mg["from"]} → {mg["to"]}</strong> '
                    f'({count} rows) · {vals_str}</div>',
                    unsafe_allow_html=True,
                )
            with gc2:
                if st.button("🗑️", key=f"del_{i}", help="Remove"):
                    st.session_state.merge_groups.pop(i)
                    st.rerun()
    else:
        st.caption("No merge groups defined. Skip to Step 4 if data looks correct.")

    # Apply merge groups
    working_df = df.copy()
    for mg in st.session_state.merge_groups:
        si, ei = mg["start_idx"], mg["end_idx"]
        for col, val in mg["values"].items():
            if val.strip() and col in working_df.columns:
                for idx in range(si, ei + 1):
                    working_df.at[idx, col] = val

    st.markdown("")

    # ── Step 4: Review & Edit ────────────────────────────────────────
    step_header(4, "Review & Edit Data")
    st.caption("Click any cell to edit. Merge group values are pre-filled.")

    edited_df = st.data_editor(
        working_df,
        use_container_width=True,
        height=min(500, 60 + len(working_df) * 35),
        hide_index=True,
        num_rows="fixed",
        key="editor",
    )

    st.markdown("")

    # ── Step 5: Export ───────────────────────────────────────────────
    step_header(5, "Select Columns & Download")
    all_cols = list(edited_df.columns)
    selected = st.multiselect(
        "Choose columns for the Excel file",
        options=all_cols,
        default=all_cols,
    )
    if not selected:
        st.warning("Select at least one column.")
        return

    df_export = edited_df[selected].copy()
    with st.expander("Preview export", expanded=False):
        st.dataframe(df_export, use_container_width=True, height=300, hide_index=True)

    st.markdown("")
    excel_bytes = build_excel(df_export, include_headers=include_headers)
    dc, ic = st.columns([1, 2])
    with dc:
        st.download_button(
            label=f"📥 Download Excel ({len(df_export)} rows × {len(selected)} cols)",
            data=excel_bytes,
            file_name="packing_list_export.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with ic:
        h = "with" if include_headers else "without"
        st.caption(f"**{len(df_export)} rows** × **{len(selected)} columns**, {h} headers.")


if __name__ == "__main__":
    main()