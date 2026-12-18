Preventive Maintenance Report Generator Tool (local Python application)

1. Open a terminal in this folder.
2. Run: python -m pip install -r requirements.txt
3. Run: python -m streamlit run app.py --server.address 127.0.0.1
4. Enter device details in Single device, or use Bulk Excel.
5. Download the generated DOCX or ZIP. Review in Microsoft Word before EDMS submission.
6. Use the How to use tab for field requirements, output details, and troubleshooting.

Bulk Excel
----------
Download devices_template.xlsx from the Bulk Excel tab. Keep the column names
exactly as supplied and add one device per row. The workbook uses these headers:

Record ID
Record Version
Form/Template Version
Asset number
Equipment Description
Service Manual ER Number
Document Description
Manufacturer Recommended Maintenance Description 1 – 4 Year PM
Manufacturer Recommended Maintenance Description 2 – 8 Year PM
Device Model
Device Serial no.
PM Registration Form ID
Date of Service
Reference Service Manual Details:
Activity Performed:
Component Replaced 1 Part Number
Component Replaced 2 Part Number
Software version:
Hardware version:
Internal battery serial Number
Detachable battery serial Number
Operational hours – Blower Hours
Operational hours – Patient Hours
Reason for component replacement
Attachment Remark:

Enter identifiers and versions as text in Excel when leading zeros matter.
Optional service fields may be left blank. Checkout results are not collected by
the tool and remain blank in generated reports.
Date of Service is copied to all service-date fields throughout the generated
report, including component history and technician date lines, in 11 pt Calibri (Body).
Reference Service Manual Details: and Activity Performed: populate their matching
fields in Annexure A when provided.
The two replacement part numbers populate Component Replacement History and
Installed components in Annexure C in the same order. Both history remarks
always show N/A. Annexure C uses 9 pt for installed part numbers and the
replacement reason. Removed components keep their template values.
Enter just the attachment name in Attachment Remark. Annexure E displays
Remark: Refer Attachment “name” and keeps the empty quotes if no name is supplied.

Generated Word filenames follow this pattern:
ER<Record ID>_V<Record Version>_<Asset number>_PM Report_<Device Model>.docx
For example: ER2258332_V00_SRC-PN-D0022_PM Report_Trilogy EV300.docx.

Template handling
-----------------
template.docx is the fixed source and includes prefilled customer information
for Philips GBS LLP Pune. During generation, the generator fills a fresh copy
with variable fields, synchronizes repeated device and record values, and
removes yellow highlighting from generated reports. The original product name,
approval names, maintenance frequencies, blank servicing fields, and Annexure D
content stay as in the source template unless explicitly mapped by the
generator.

Generated Word files are not password protected and are not an EDMS approval
tool. Do not reuse this application for unrelated equipment without reviewing
the fixed maintenance content. Keep processing local and follow company
information handling policies.
