from flask import Flask, request, send_file
from copy import copy
import openpyxl
import tempfile
import traceback
import re

app = Flask(__name__)

# ---------- Constants ----------
KEY_TAG = "Tag"             # primary Tag column name; we also recognize "OTag"
KEY_DSP = "DSP_NAME"        # input header uses DSP_NAME
KEY_CUSTOM_TAG = "CustomTag"

# DSP constant names (expected values in DSP column)
KEY_ADV = "ADVERTISING"
KEY_DBM = "DBM"
KEY_DCM = "DCM"
KEY_INMOBI = "INMOBI"
KEY_ADMARVEL = "ADMARVEL"
KEY_DATAXU = "DATAXU"
KEY_AMAZON = "AMAZON"

# Click-macro tokens used for insertion
CLICK_MACRO_MAP = {
    KEY_ADV: "${CLICK_URL_ADVERTISER},",
    KEY_DBM: "${CLICK_URL_DBM},",
    KEY_DCM: "${CLICK_URL_DCM},",
    KEY_INMOBI: "${CLICK_URL_INMOBI},",
    KEY_ADMARVEL: "${CLICK_URL_ADMARVEL},",
    KEY_DATAXU: "${CLICK_URL_DATAXU},",
    KEY_AMAZON: "${CLICK_URL_AMAZON},"
}

# ---------- Utilities ----------
def headers(sheet):
    # returns list of header text (row 1)
    return [ (c.value.strip() if isinstance(c.value, str) else ("" if c.value is None else str(c.value))) for c in sheet[1] ]

def find_col_index_case_insensitive(sheet, col_name):
    if not col_name:
        return -1
    col_name_l = col_name.strip().lower()
    for i, h in enumerate(headers(sheet)):
        if isinstance(h, str) and h.strip().lower() == col_name_l:
            return i
    return -1

def find_first_of(sheet, names):
    for name in names:
        idx = find_col_index_case_insensitive(sheet, name)
        if idx != -1:
            return idx
    return -1

def get_column_values(sheet, col_idx):
    out = []
    if col_idx < 0:
        return out
    for row in sheet.iter_rows(min_row=2):
        if col_idx < len(row):
            v = row[col_idx].value
        else:
            v = None
        out.append("" if v is None else str(v))
    return out

# ---------- Ported logic ----------
def preprocess_sheet(sheet):
    """Mirror Java preprocessSheet: modifies Tag/OTag column values for known patterns"""
    tag_idx = find_first_of(sheet, [KEY_TAG, "OTag"])
    if tag_idx == -1:
        return
    for row in sheet.iter_rows(min_row=2):
        if tag_idx >= len(row):
            continue
        cell = row[tag_idx]
        if cell is None or cell.value is None:
            continue
        tag = str(cell.value)
        # replace long placeholder pattern -> simplified cb placeholder (same as Java)
        tag = tag.replace(
            "${CLICK_URL}',cb:'${CACHEBUSTER}',params:{pdata:{intent:{'intent_var1':'intent_val1', 'intent_var2':'intent_val2'}, 'report_var1':'report_val1', 'report_var2':'report_val2', 'DSP_NAME':'DV360'}}};",
            "${CLICK_URL}',cb:'${CACHEBUSTER}'};"
        )
        # replace "curl" -> "ptcurl"
        tag = tag.replace("curl", "ptcurl")
        cell.value = tag

def parse_intent_param_columns(sheet):
    """Return intent_names, intent_map, param_names, param_map (maps name->list-of-values per row)"""
    hdrs = headers(sheet)
    intent_names = []
    param_names = []
    intent_map = {}
    param_map = {}
    for i, h in enumerate(hdrs):
        if not isinstance(h, str):
            continue
        low = h.strip().lower()
        if low.startswith("intent_"):
            # keep remainder of header after first underscore (preserve case)
            name = h.split("_", 1)[1]
            intent_names.append(name)
            intent_map[name] = get_column_values(sheet, i)
        elif low.startswith("param_"):
            name = h.split("_", 1)[1]
            param_names.append(name)
            param_map[name] = get_column_values(sheet, i)
    return intent_names, intent_map, param_names, param_map

def ensure_custom_tag_column(sheet):
    """Ensure CustomTag header exists; return zero-based index of column"""
    idx = find_col_index_case_insensitive(sheet, KEY_CUSTOM_TAG)
    if idx != -1:
        return idx
    # add new column at the end
    last_col = sheet.max_column
    sheet.cell(row=1, column=last_col + 1, value=KEY_CUSTOM_TAG)
    return last_col  # zero-based index for the new column

def _insert_pzn_data_into_tag(tag, pznData):
    """Robust insertion of pznData into tag:
       - If cb:'${CACHEBUSTER}' exists, insert pznData just before it
       - Else try to find known macro tokens and insert after the macro token
       - Else insert before the final '}' before optional ';' as fallback
    """
    if not pznData:
        return tag

    # If 'params' already present, skip insertion (avoid duplication)
    if "params:" in tag:
        return tag

    # 1) prefer insertion before cb pattern
    cb_pattern = re.search(r"cb\s*:\s*'?\$\{CACHEBUSTER\}'?", tag)
    if cb_pattern:
        idx = cb_pattern.start()
        prefix = tag[:idx]
        suffix = tag[idx:]
        # ensure we preserve comma separation correctly
        if prefix.endswith(","):
            insert = pznData + ","
        else:
            insert = "," + pznData + ","
        return prefix + insert + suffix

    # 2) try to replace click-macro tokens
    for macro in CLICK_MACRO_MAP.values():
        if macro in tag:
            # macro typically contains trailing comma in our mapping; insert pznData after that comma
            return tag.replace(macro, macro + pznData + ",")

    # 3) fallback: insert before the last closing brace '}' (before semicolon if present)
    # Find last '}' prior to final semicolon (if any)
    semicolon_pos = tag.rfind(";")
    search_end = semicolon_pos if semicolon_pos != -1 else len(tag)
    last_brace = tag.rfind("}", 0, search_end)
    if last_brace != -1:
        prefix = tag[:last_brace]
        suffix = tag[last_brace:]
        # prefix may end with a comma or not
        if prefix.endswith(","):
            insert = pznData + ","
        else:
            insert = "," + pznData + ","
        return prefix + insert + suffix

    # 4) if nothing worked, append at end
    return tag + pznData

def generate_display_tags(sheet):
    # Mandatory columns check (Tag/OTag, DSP_NAME, CustomTag)
    missing = []
    if find_first_of(sheet, [KEY_TAG, "OTag"]) == -1:
        missing.append(KEY_TAG + "/OTag")
    if find_col_index_case_insensitive(sheet, KEY_DSP) == -1:
        missing.append(KEY_DSP)
    # ensure CustomTag exists or we will create it below; do not treat as missing
    if missing:
        raise RuntimeError("Missing mandatory column(s) for DISPLAY: " + ", ".join(missing))

    intent_names, intent_map, param_names, param_map = parse_intent_param_columns(sheet)

    tag_idx = find_first_of(sheet, [KEY_TAG, "OTag"])
    dsp_idx = find_col_index_case_insensitive(sheet, KEY_DSP)
    custom_idx = ensure_custom_tag_column(sheet)  # zero-based

    tag_list = get_column_values(sheet, tag_idx)
    dsp_list = get_column_values(sheet, dsp_idx)

    # Setup params template (follow Java exactly — no locale here; locale added in postprocess)
    if intent_names and param_names:
        params_template = "params:{pdata:{intent:{%s},%s}}"
        params_template_both = "params:{pdata:{intent:{%s},'EXCHANGE_ID':'${EXCHANGE_ID}','PUBLISHER_ID':'${PUBLISHER_ID}','SOURCE_URL':'${SOURCE_URL}','UNIVERSAL_SITE_ID':'${UNIVERSAL_SITE_ID}','CREATIVE_ID':'${CREATIVE_ID}','AUCTION_ID':'${AUCTION_ID}',%s}}"
        # Java chooses the longer template when both intent & params present — we'll use longer to match expected
        params_template = params_template_both
    elif intent_names:
        params_template = "params:{pdata:{intent:{%s},'EXCHANGE_ID':'${EXCHANGE_ID}','PUBLISHER_ID':'${PUBLISHER_ID}','SOURCE_URL':'${SOURCE_URL}','UNIVERSAL_SITE_ID':'${UNIVERSAL_SITE_ID}','CREATIVE_ID':'${CREATIVE_ID}','AUCTION_ID':'${AUCTION_ID}'}}"
    elif param_names:
        params_template = "params:{pdata:'EXCHANGE_ID':'${EXCHANGE_ID}','PUBLISHER_ID':'${PUBLISHER_ID}','SOURCE_URL':'${SOURCE_URL}','UNIVERSAL_SITE_ID':'${UNIVERSAL_SITE_ID}','CREATIVE_ID':'${CREATIVE_ID}','AUCTION_ID':'${AUCTION_ID}',{%s}}"
    else:
        params_template = ""

    custom_tags = []
    row_count = len(tag_list)
    for i in range(row_count):
        tag = "" if tag_list[i] is None else str(tag_list[i])
        dsp_type = dsp_list[i] if i < len(dsp_list) else ""

        # Build intentVal string
        intent_val = ""
        if intent_names:
            parts = []
            for name in intent_names:
                vals = intent_map.get(name, [""] * row_count)
                val = vals[i] if i < len(vals) else ""
                parts.append("'" + name + "':'" + (val or "") + "'")
            intent_val = ",".join(parts)

        # Build paramVal string
        param_val = ""
        if param_names:
            parts = []
            for name in param_names:
                vals = param_map.get(name, [""] * row_count)
                val = vals[i] if i < len(vals) else ""
                parts.append("'" + name + "':'" + (val or "") + "'")
            param_val = ",".join(parts)

        # Build pznData based on templates (match Java formatting and order)
        if params_template:
            try:
                if intent_val and param_val:
                    # prefer two-argument formatting if template accepts it
                    pznData = params_template % (intent_val, param_val)
                elif intent_val:
                    pznData = params_template % intent_val
                elif param_val:
                    pznData = params_template % param_val
                else:
                    pznData = ""
            except TypeError:
                # fallback if template expects different formatting
                if intent_val:
                    pznData = params_template.replace("%s", intent_val, 1)
                else:
                    pznData = params_template
        else:
            pznData = ""

        # Insert pznData into tag
        if pznData:
            new_tag = _insert_pzn_data_into_tag(tag, pznData)
        else:
            new_tag = tag

        custom_tags.append(new_tag)

    # Write custom tags back to sheet (CustomTag column)
    for i, ct in enumerate(custom_tags):
        row_num = i + 2
        sheet.cell(row=row_num, column=custom_idx + 1, value=ct)

def generate_video_tags(sheet):
    # Mandatory columns check: Tag and CustomTag (we'll ensure CustomTag exists)
    if find_first_of(sheet, [KEY_TAG, "OTag"]) == -1:
        raise RuntimeError("Missing Tag/OTag column for VIDEO")
    custom_idx = ensure_custom_tag_column(sheet)

    intent_names, intent_map, param_names, param_map = parse_intent_param_columns(sheet)
    tag_idx = find_first_of(sheet, [KEY_TAG, "OTag"])

    tag_list = get_column_values(sheet, tag_idx)
    row_count = len(tag_list)

    # Build params_template for video similar to Java
    if intent_names and param_names:
        params_template = "&exconfig={pdata:{intent:{%s},%s}}"
    elif intent_names:
        params_template = "&exconfig={pdata:{intent:{%s}}}"
    elif param_names:
        params_template = "&exconfig={pdata:{%s}}"
    else:
        params_template = ""

    custom_tags = []
    for i in range(row_count):
        tag = "" if tag_list[i] is None else str(tag_list[i])

        # build intentVal and paramVal
        intent_val = ""
        if intent_names:
            parts = []
            for name in intent_names:
                vals = intent_map.get(name, [""] * row_count)
                val = vals[i] if i < len(vals) else ""
                parts.append("'" + name + "':'" + (val or "") + "'")
            intent_val = ",".join(parts)

        param_val = ""
        if param_names:
            parts = []
            for name in param_names:
                vals = param_map.get(name, [""] * row_count)
                val = vals[i] if i < len(vals) else ""
                parts.append("'" + name + "':'" + (val or "") + "'")
            param_val = ",".join(parts)

        if params_template:
            try:
                if intent_val and param_val:
                    pznData = params_template % (intent_val, param_val)
                elif intent_val:
                    pznData = params_template % intent_val
                elif param_val:
                    pznData = params_template % param_val
                else:
                    pznData = ""
            except TypeError:
                # fallback
                if intent_val:
                    pznData = params_template.replace("%s", intent_val, 1)
                else:
                    pznData = params_template
        else:
            pznData = ""

        new_tag = tag + pznData if pznData else tag
        custom_tags.append(new_tag)

    # write back
    for i, ct in enumerate(custom_tags):
        row_num = i + 2
        sheet.cell(row=row_num, column=custom_idx + 1, value=ct)

def postprocess_sheet(sheet):
    """Insert locale and replace SOURCE_URL -> SOURCE_URL_ENC in CustomTag (Java equivalent)."""
    li_idx = find_col_index_case_insensitive(sheet, "Param_LI_NAME")
    custom_idx = find_col_index_case_insensitive(sheet, KEY_CUSTOM_TAG)
    if li_idx == -1 or custom_idx == -1:
        # nothing to do
        return

    for rnum, row in enumerate(sheet.iter_rows(min_row=2), start=2):
        # safe checks
        if li_idx >= len(row) or custom_idx >= len(row):
            continue
        li_cell = row[li_idx]
        custom_cell = row[custom_idx]
        if li_cell is None or li_cell.value is None:
            continue
        if custom_cell is None or custom_cell.value is None:
            continue

        li_val = str(li_cell.value)
        custom_tag = str(custom_cell.value)

        # determine locale suffix from Param_LI_NAME (last two chars)
        suffix = li_val[-2:] if len(li_val) >= 2 else ""
        locale_value = ""
        if suffix == "en":
            locale_value = "'locale':'en'"
        elif suffix == "es":
            locale_value = "'locale':'es'"
        elif suffix == "fr":
            locale_value = "'locale':'fr'"

        if locale_value:
            # insert before "'EXCHANGE_ID':"
            idx = custom_tag.find("'EXCHANGE_ID':")
            if idx != -1:
                custom_tag = custom_tag[:idx] + locale_value + "," + custom_tag[idx:]
            else:
                # fallback: try variant with no spaces
                idx2 = custom_tag.find("'EXCHANGE_ID':'")
                if idx2 != -1:
                    custom_tag = custom_tag[:idx2] + locale_value + "," + custom_tag[idx2:]

        # Replace ${SOURCE_URL} with ${SOURCE_URL_ENC}
        custom_tag = custom_tag.replace("${SOURCE_URL}", "${SOURCE_URL_ENC}")

        sheet.cell(row=rnum, column=custom_idx + 1, value=custom_tag)

def remove_tag_column(sheet):
    idx = find_first_of(sheet, [KEY_TAG, "OTag"])
    if idx != -1:
        # openpyxl delete_cols expects 1-based index
        sheet.delete_cols(idx + 1)

# ---------- Output mapping headers ----------
OUTPUT_HEADERS = [
    "Creative name",
    "Dimensions (width x height)",
    "Third-party tag",
    "Landing page URL",
    "Expanding direction",
    "Expands on hover (\"Yes\" or \"No\")",
    "Requires HTML5 (\"Yes\" or \"No\")",
    "Requires MRAID (\"Yes\" or \"No\")",
    "Requires ping for attribution (\"Yes\" or \"No\")",
    "Integration code (Optional)",
    "Notes (Optional)"
]

def build_output_workbook_from_sheet(sheet, default_landing_url, retailer_map):
    """Build final output workbook mapping columns and copying a simple font style from the input creative cell."""
    out_wb = openpyxl.Workbook()
    out_sheet = out_wb.active
    out_sheet.title = "Processed"

    # write header row
    for c_idx, h in enumerate(OUTPUT_HEADERS, start=1):
        cell = out_sheet.cell(row=1, column=c_idx, value=h)
        # copy font & alignment from input A1 if present
        try:
            cell.font = copy(sheet["A1"].font)
            cell.alignment = copy(sheet["A1"].alignment)
        except Exception:
            pass

    # find required input columns
    creative_idx = find_col_index_case_insensitive(sheet, "Param_LI_NAME")
    dimensions_idx = find_col_index_case_insensitive(sheet, "Intent_AD_SIZE")
    customtag_idx = find_col_index_case_insensitive(sheet, KEY_CUSTOM_TAG)

    out_row = 2
    for row in sheet.iter_rows(min_row=2):
        creative = ""
        dimensions = ""
        third_party_tag = ""

        if creative_idx != -1 and creative_idx < len(row) and row[creative_idx].value is not None:
            creative = str(row[creative_idx].value)
        if dimensions_idx != -1 and dimensions_idx < len(row) and row[dimensions_idx].value is not None:
            dimensions = str(row[dimensions_idx].value)
        if customtag_idx != -1 and customtag_idx < len(row) and row[customtag_idx].value is not None:
            third_party_tag = str(row[customtag_idx].value)

        ck = creative.lower()
        # landing mapping via retailer_map (expects keys like 'kfc' => url)
        landing = ""
        matched = False
        for retailer_key, url in retailer_map.items():
            search_pattern = f"_{retailer_key}_"
            if search_pattern in ck:
                landing = url
                matched = True
                break
        if not matched:
            landing = default_landing_url or ""

        requires_html5 = "Yes" if "mob-web" in ck else ""


        row_values = [
            creative,
            dimensions,
            third_party_tag,
            landing,
            "", "", requires_html5, "", "", "", ""
        ]

        for col_idx, val in enumerate(row_values, start=1):
            cell = out_sheet.cell(row=out_row, column=col_idx, value=val)
            # try copying basic font/alignment from creative cell
            try:
                if creative_idx != -1 and creative_idx < len(row):
                    ref_cell = row[creative_idx]
                    if getattr(ref_cell, "has_style", False):
                        cell.font = copy(ref_cell.font)
                        cell.alignment = copy(ref_cell.alignment)
            except Exception:
                pass

        out_row += 1

    return out_wb

# ---------- Simple UI HTML (inline) ----------
HTML_TEMPLATE = """<!doctype html>
<html>
  <head><meta charset="utf-8"><title>Tag Processor</title>
  <style>
    body {{ font-family: Arial, sans-serif; max-width: 900px; margin: 24px auto; }}
    label {{ display:block; margin-top:12px; font-weight:600; }}
    input[type=text], textarea {{ width:100%; padding:8px; box-sizing:border-box; }}
    .small {{ font-size:0.9rem; color:#444; }}
    .error {{ margin-top:12px; padding:10px; border:1px solid #c00; background:#fee; color:#900; white-space:pre-wrap; }}
    button {{ margin-top:12px; padding:8px 14px; background:#007bff; color:white; border:0; border-radius:4px; cursor:pointer; }}
  </style>
  </head>
  <body>
    <h2>Tag Processor (Upload .xlsx)</h2>
    <form method="post" enctype="multipart/form-data">
      <label>Excel file (.xlsx):</label>
      <input type="file" name="file" accept=".xlsx" required>

      <label>Tag Type:</label>
      <select name="tagType">
        <option value="DISPLAY">DISPLAY</option>
        <option value="VIDEO">VIDEO</option>
        <option value="ALL">ALL</option>
      </select>

      <label>Default Landing Page URL (applies when no retailer-specific match):</label>
      <input type="text" name="defaultLanding" placeholder="https://www.example.com/landing">

      <label>Retailer mappings (format: retailer1=url1;retailer2=url2 )</label>
      <textarea name="retailerMappings" rows="3" placeholder="retailerA=https://a.com;retailerB=https://b.com"></textarea>
      <div class="small">When a creative name contains <code>_retailer_</code> (underscores around retailer), the corresponding URL will be used.</div>

      <br>
      <button type="submit">Process and Download</button>
    </form>

    {error}
  </body>
</html>
"""

def render_page(error_message=None):
    if not error_message:
        em = ""
    else:
        em = f"<div class='error'>{error_message}</div>"
    return HTML_TEMPLATE.format(error=em)

@app.route("/", methods=["GET", "POST"])
def upload_and_process():
    if request.method == "GET":
        return render_page()

    try:
        uploaded = request.files.get("file")
        tag_type = (request.form.get("tagType") or "DISPLAY").strip().upper()
        if uploaded is None or uploaded.filename == "":
            return render_page("No file uploaded.")

        if not uploaded.filename.lower().endswith(".xlsx"):
            return render_page("Only .xlsx files are supported. Please save your Excel as .xlsx and try again.")

        default_landing = (request.form.get("defaultLanding") or "").strip()
        retailer_mappings_raw = (request.form.get("retailerMappings") or "").strip()

        # parse retailer mappings like: retailer1=url1;retailer2=url2
        retailer_map = {}
        if retailer_mappings_raw:
            pairs = [p.strip() for p in retailer_mappings_raw.split(";") if p.strip()]
            for pair in pairs:
                if "=" in pair:
                    k, v = pair.split("=", 1)
                    k = k.strip().lower()
                    v = v.strip()
                    if k and v:
                        retailer_map[k] = v

        # Save incoming file to temp
        tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
        uploaded.save(tmp_in.name)
        tmp_in.close()

        wb = openpyxl.load_workbook(tmp_in.name)
        sheet = wb.active

        # run conversion steps (mirrors Java)
        preprocess_sheet(sheet)
        if tag_type == "DISPLAY":
            generate_display_tags(sheet)
        elif tag_type == "VIDEO":
            generate_video_tags(sheet)
        elif tag_type == "ALL":
            generate_display_tags(sheet)
            generate_video_tags(sheet)
        else:
            return render_page(f"Invalid tagType: {tag_type}")

        postprocess_sheet(sheet)   # add locale & replace SOURCE_URL
        remove_tag_column(sheet)   # remove original Tag/OTag

        # create final output workbook with desired mapped headers
        out_wb = build_output_workbook_from_sheet(sheet, default_landing, retailer_map)

        # save and send
        tmp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
        out_wb.save(tmp_out.name)
        out_wb.close()
        wb.close()

        return send_file(tmp_out.name, as_attachment=True, download_name="processed_output.xlsx")

    except Exception as e:
        tb = traceback.format_exc()
        return render_page(f"Error during processing: {str(e)}\n\n{tb}")

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
