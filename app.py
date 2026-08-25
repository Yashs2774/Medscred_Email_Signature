#!/usr/bin/env python3
"""
Generate individual email signature .html files for everyone listed in the
Excel sheet, using the exact same layout/markup as Email_Signature_generator.html.

Usage:
    python3 generate_signatures.py

Reads:  Copy_of_For_Email_Signature_6903943948754436450.xlsx
Writes: signatures/<name>.html   (one file per person)
        signatures/email-signatures.zip (all of them zipped together)
"""

import re
import zipfile
from pathlib import Path

import openpyxl

# ----------------------------------------------------------------------
# CONFIG - same constants as the HTML generator tool
# ----------------------------------------------------------------------
ICONS = {
    "phone": "https://medscred-s3-bucket.s3.ap-south-1.amazonaws.com/uploads/6fd67684-0a7c-4f46-aafb-f811b77d5ae3.png",
    "email": "https://medscred-s3-bucket.s3.ap-south-1.amazonaws.com/uploads/77bff0a5-aba5-49a5-a8ce-b0a77c439b72.png",
    "web": "https://medscred-s3-bucket.s3.ap-south-1.amazonaws.com/uploads/9cb4a437-0ef3-4487-949d-fdb77f306f2b.png",
    "linkedin": "https://medscred-s3-bucket.s3.ap-south-1.amazonaws.com/uploads/af0a7e1d-c1db-44ea-a8e0-75c2b189c428.png",
}
WEBSITE_URL = "https://medscred.com"
WEBSITE_LABEL = "www.medscred.com"

EXCEL_FILE = "Copy_of_For_Email_Signature_6903943948754436450.xlsx"
OUTPUT_DIR = Path("signatures")

# Expected column headers (row 2 of the sheet), in order
EXPECTED_HEADERS = [
    "Full name",
    "Email address",
    "Phone number",
    "Job title",
    "Profile photo URL",
    "LinkedIn profile URL",
]


def escape_html(text: str) -> str:
    """Same escaping the JS escapeHtml() does."""
    if not text:
        return ""
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
    )


def file_name_for(name: str) -> str:
    """Same slugify logic as fileNameFor() in the HTML tool."""
    safe = (name or "signature").strip().lower()
    safe = re.sub(r"[^a-z0-9]+", "-", safe)
    safe = safe.strip("-")
    return f"signature-{safe or 'untitled'}.html"


def build_signature_html(d: dict) -> str:
    """Exact same markup as buildSignatureHTML() in the original tool."""
    phone_href = re.sub(r"[^\d+]", "", d.get("phone") or "")
    linkedin_href = d.get("linkedin") or "#"
    photo_src = d.get("photoUrl") or "https://via.placeholder.com/125x125?text=Photo"
    safe_name = escape_html(d.get("name") or "Full Name")
    safe_title = escape_html(d.get("title") or "Job Title")
    safe_phone = escape_html(d.get("phone") or "")
    safe_email = escape_html(d.get("email") or "")

    return f"""<!DOCTYPE html>
<html>

<head>
  <meta charset="UTF-8" />
  <title>Email Signature</title>
</head>

<body style="margin:0; padding:0; background:#ffffff;">

  <table cellpadding="0" cellspacing="0" border="0" style="
    width:500px;
    font-family:Aptos,'Segoe UI',Arial,sans-serif;
    color:#111827;
    border-collapse:collapse;
  ">
    <tr>
      <td valign="middle" style="
    width:140px;
    border-right:2px solid #D1D5DB;
  ">

        <!-- Profile photo → links to LinkedIn -->
        <a href="{linkedin_href}" target="_blank" style="display:block;border:0;">
          <img
            src="{photo_src}"
            width="125" alt="{safe_name}" style="
        display:block;
        border:0;
        outline:none;
        text-decoration:none;
        width:125px;
        height:auto;
      " />
        </a>

      </td>

      <td valign="top" style="width:340px; padding-left:14px;">
        <div
          style="font-size:20px;line-height:26px;font-weight:800;letter-spacing:0.5px;color:#000000;margin-bottom:2px;">
          {safe_name.upper()}
        </div>
        <div style="font-size:13px;font-weight:600;color:#000000;margin-bottom:10px;">
          {safe_title}
        </div>
        <table cellpadding="0" cellspacing="0" border="0" width="100%"
          style="width:100%;border-collapse:collapse;font-family:Aptos,'Segoe UI',Arial,sans-serif;color:#111827;">
          <tr>
            <td valign="middle" style="padding-right:10px;padding-bottom:7px;width:20px;">
              <!-- Phone icon → links to phone -->
              <a href="tel:{phone_href}" style="display:block;border:0;">
                <img
                  src="{ICONS['phone']}"
                  width="14" alt="Phone" style="display:block;width:14px;height:14px;border:0;" />
              </a>
            </td>
            <td valign="middle" style="padding-bottom:7px;font-size:12px;line-height:16px;color:#000000;">
              <a href="tel:{phone_href}" style="color:#000000;text-decoration:none;">{safe_phone}</a>
            </td>
          </tr>
          <tr>
            <td valign="middle" style="padding-right:10px;padding-bottom:7px;width:20px;">
              <!-- Email icon → links to email -->
              <a href="mailto:{safe_email}" style="display:block;border:0;">
                <img
                  src="{ICONS['email']}"
                  width="14" alt="Email" style="display:block;width:14px;height:14px;border:0;" />
              </a>
            </td>
            <td valign="middle" style="padding-bottom:7px;font-size:12px;line-height:16px;color:#000000;">
              <a href="mailto:{safe_email}" style="color:#000000;text-decoration:none;">{safe_email}</a>
            </td>
          </tr>
          <tr>
            <td valign="middle" style="padding-right:10px;padding-bottom:7px;width:20px;">
              <!-- Website icon → links to website -->
              <a href="{WEBSITE_URL}" target="_blank" style="display:block;border:0;">
                <img
                  src="{ICONS['web']}"
                  width="14" alt="Website" style="display:block;width:14px;height:14px;border:0;" />
              </a>
            </td>
            <td valign="middle" style="padding-bottom:7px;font-size:12px;line-height:16px;color:#000000;">
              <a href="{WEBSITE_URL}" target="_blank"
                style="color:#000000;text-decoration:none;">{WEBSITE_LABEL}</a>
            </td>
          </tr>
          <tr>
            <td valign="middle" style="padding-right:10px;width:20px;">
              <!-- LinkedIn icon → links to LinkedIn -->
              <a href="{linkedin_href}" target="_blank" style="display:block;border:0;">
                <img
                  src="{ICONS['linkedin']}"
                  width="14" alt="LinkedIn" style="display:block;width:14px;height:14px;border:0;" />
              </a>
            </td>
            <td valign="middle" style="font-size:12px;line-height:16px;color:#000000;">
              <a href="{linkedin_href}" target="_blank"
                style="color:#000000;text-decoration:none;">{safe_name}</a>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>

</body>

</html>"""


def read_people(excel_path: str):
    """Read every person row from the Excel sheet, starting after the header row."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    # Find the header row (the row containing "Full name")
    header_row_idx = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
        if row and row[0] and str(row[0]).strip() == "Full name":
            header_row_idx = i
            break
    if header_row_idx is None:
        raise ValueError("Could not find header row with 'Full name' in the sheet")

    people = []
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        name = row[0]
        if not name or not str(name).strip():
            continue
        email = row[1] or ""
        phone = row[2] or ""
        title = row[3] or ""
        photo_url = row[4] or ""
        linkedin = row[5] or ""
        people.append(
            {
                "name": str(name).strip(),
                "email": str(email).strip(),
                "phone": str(phone).strip(),
                "title": str(title).strip(),
                "photoUrl": str(photo_url).strip(),
                "linkedin": str(linkedin).strip(),
            }
        )
    return people


def main():
    OUTPUT_DIR.mkdir(exist_ok=True)
    people = read_people(EXCEL_FILE)

    if not people:
        print("No people found in the sheet.")
        return

    generated_files = []
    for person in people:
        html = build_signature_html(person)
        fname = file_name_for(person["name"])
        fpath = OUTPUT_DIR / fname
        fpath.write_text(html, encoding="utf-8")
        generated_files.append(fpath)
        print(f"Generated: {fpath}")

    # Zip them all together too
    zip_path = OUTPUT_DIR / "email-signatures.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for fpath in generated_files:
            zf.write(fpath, arcname=fpath.name)

    print(f"\nDone. {len(generated_files)} signatures generated in '{OUTPUT_DIR}/'")
    print(f"Zip file: {zip_path}")


if __name__ == "__main__":
    main()