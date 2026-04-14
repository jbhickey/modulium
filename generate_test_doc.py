"""Generate a sample master document for testing Modulium."""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

# ── Preamble (before any heading) ──
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('ACME Engineering Consultants')
run.bold = True
run.font.size = Pt(16)
run.font.color.rgb = RGBColor(0x33, 0x33, 0x99)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('<<PROJECT NAME>>')
run.bold = True
run.font.size = Pt(14)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run('Prepared for: <<CLIENT NAME>>').font.size = Pt(12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run('Reference: <<JOB NUMBER>>  |  Date: <<DATE>>').font.size = Pt(10)

doc.add_paragraph()  # spacer

# ══════════════════════════════════════
# H1: Introduction
# ══════════════════════════════════════
doc.add_heading('Introduction', level=1)

doc.add_paragraph(
    'This report has been prepared by ACME Engineering Consultants on behalf of '
    '<<CLIENT NAME>> for the <<PROJECT NAME>> project (Ref: <<JOB NUMBER>>). '
    'The purpose of this document is to present our findings, methodology, and '
    'recommendations.'
)

# H2: Background
doc.add_heading('Background', level=2)
doc.add_paragraph(
    'The site is located at <<SITE ADDRESS>> and comprises approximately '
    '<<SITE AREA>> hectares of mixed-use land. Previous investigations were '
    'conducted in 2019 and 2022, the findings of which have been reviewed as '
    'part of this assessment.'
)

# H2: Scope of Works
doc.add_heading('Scope of Works', level=2)
doc.add_paragraph('The scope of this engagement includes:')
items = [
    'Desktop review of existing documentation and historical records',
    'Site walkover and visual inspection',
    'Field investigation program including sampling and testing',
    'Laboratory analysis of collected samples',
    'Data interpretation and engineering assessment',
    'Preparation of this report with recommendations',
]
for item in items:
    doc.add_paragraph(item, style='List Bullet')

# H2: Limitations
doc.add_heading('Limitations', level=2)
doc.add_paragraph(
    'This report has been prepared for the exclusive use of <<CLIENT NAME>> and '
    'their agents. It should not be relied upon by third parties without the '
    'express written consent of ACME Engineering Consultants. The findings are '
    'based on conditions observed at the time of investigation.'
)

# ══════════════════════════════════════
# H1: Site Description
# ══════════════════════════════════════
doc.add_heading('Site Description', level=1)

doc.add_paragraph(
    'The subject site is situated at <<SITE ADDRESS>> within the <<LOCAL COUNCIL>> '
    'local government area. The following sections describe the key characteristics '
    'of the site as observed during our investigation.'
)

# H2: Topography & Drainage
doc.add_heading('Topography and Drainage', level=2)
doc.add_paragraph(
    'The site is generally flat with a gentle fall of approximately 1-2% towards '
    'the south-east. Surface water drainage appears to follow natural topography '
    'towards an existing stormwater easement along the southern boundary.'
)

# H2: Existing Structures
doc.add_heading('Existing Structures', level=2)
doc.add_paragraph(
    'At the time of investigation, the site contained a single-storey commercial '
    'building of approximately 450m\u00b2 footprint, associated car parking, and '
    'landscaped areas. Services observed include water, sewer, electrical, and '
    'telecommunications connections.'
)

# H2: Vegetation
doc.add_heading('Vegetation', level=2)
doc.add_paragraph(
    'The site is predominantly cleared with maintained lawn and garden beds. '
    'Several mature eucalyptus trees (estimated 10-15m height) are present along '
    'the western boundary. No significant vegetation was observed in the proposed '
    'development footprint.'
)

# ══════════════════════════════════════
# H1: Investigation Methodology
# ══════════════════════════════════════
doc.add_heading('Investigation Methodology', level=1)

doc.add_paragraph(
    'The field investigation was conducted on <<INVESTIGATION DATE>> in '
    'accordance with relevant Australian Standards and industry best practice.'
)

# H2: Desktop Review
doc.add_heading('Desktop Review', level=2)
doc.add_paragraph(
    'A desktop review was undertaken including examination of published geological '
    'maps, previous investigation reports, aerial photography, and regulatory '
    'database searches. Key documents reviewed are listed in the References section.'
)

# H2: Field Investigation
doc.add_heading('Field Investigation', level=2)
doc.add_paragraph(
    'The field program comprised the following activities:'
)

# H3: Boreholes
doc.add_heading('Boreholes', level=3)
doc.add_paragraph(
    'A total of <<NUM BOREHOLES>> boreholes were drilled to depths ranging from '
    '3.0m to 15.0m below ground level using a truck-mounted drill rig. Borehole '
    'logs are presented in Appendix A.'
)

# H3: Test Pits
doc.add_heading('Test Pits', level=3)
doc.add_paragraph(
    '<<NUM TEST PITS>> test pits were excavated to depths of 2.0-3.5m using a '
    '5-tonne excavator. Detailed logs are provided in Appendix B.'
)

# H3: In-Situ Testing
doc.add_heading('In-Situ Testing', level=3)
doc.add_paragraph(
    'Standard Penetration Tests (SPTs) were conducted at 1.5m intervals within '
    'boreholes. Dynamic Cone Penetrometer (DCP) testing was performed at each '
    'test pit location to a maximum depth of 1.2m.'
)

# H2: Laboratory Testing
doc.add_heading('Laboratory Testing', level=2)
doc.add_paragraph(
    'Selected soil samples were submitted to a NATA-accredited laboratory for '
    'the following analyses:'
)

# Table: lab tests
table = doc.add_table(rows=6, cols=3)
table.style = 'Table Grid'
table.alignment = WD_TABLE_ALIGNMENT.CENTER
headers = ['Test', 'Standard', 'No. of Tests']
data = [
    ['Particle Size Distribution', 'AS 1289.3.6.1', '12'],
    ['Atterberg Limits', 'AS 1289.3.1.1 / 3.2.1', '8'],
    ['Moisture Content', 'AS 1289.2.1.1', '24'],
    ['Unconfined Compressive Strength', 'AS 4133.4.1', '6'],
    ['Chemical Suite (pH, EC, SO\u2084)', 'AS 1289.4.3.1', '10'],
]
for i, h in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
for r, row_data in enumerate(data):
    for c, val in enumerate(row_data):
        table.rows[r + 1].cells[c].text = val

# ══════════════════════════════════════
# H1: Results
# ══════════════════════════════════════
doc.add_heading('Results', level=1)

doc.add_paragraph(
    'The following sections summarise the key findings from the investigation '
    'program. Detailed results are provided in the appendices.'
)

# H2: Subsurface Conditions
doc.add_heading('Subsurface Conditions', level=2)
doc.add_paragraph(
    'The subsurface profile generally comprised the following sequence:'
)
items = [
    'FILL: 0.0-0.5m — Sandy clay fill with gravel and brick fragments',
    'TOPSOIL: 0.0-0.3m — Dark brown sandy clay with root fibres',
    'CLAY: 0.3-4.0m — Stiff to very stiff, grey-brown silty clay (Residual)',
    'SILTSTONE: 4.0m+ — Extremely weathered to moderately weathered siltstone',
]
for item in items:
    doc.add_paragraph(item, style='List Bullet')

# H2: Groundwater
doc.add_heading('Groundwater', level=2)
doc.add_paragraph(
    'Groundwater was encountered in <<NUM GW BORES>> of the <<NUM BOREHOLES>> '
    'boreholes at depths ranging from 3.5m to 6.0m below ground level. '
    'Groundwater levels may fluctuate seasonally and in response to rainfall events.'
)

# H2: Laboratory Results
doc.add_heading('Laboratory Results', level=2)
doc.add_paragraph(
    'Laboratory test results are summarised in the table below. Full certificates '
    'are provided in Appendix C.'
)

table2 = doc.add_table(rows=4, cols=4)
table2.style = 'Table Grid'
table2.alignment = WD_TABLE_ALIGNMENT.CENTER
h2 = ['Parameter', 'Min', 'Max', 'Average']
d2 = [
    ['Plasticity Index (%)', '12', '35', '22'],
    ['Moisture Content (%)', '15', '42', '28'],
    ['UCS (MPa)', '0.8', '12.5', '5.2'],
]
for i, h in enumerate(h2):
    cell = table2.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
for r, row_data in enumerate(d2):
    for c, val in enumerate(row_data):
        table2.rows[r + 1].cells[c].text = val

# ══════════════════════════════════════
# H1: Assessment & Recommendations
# ══════════════════════════════════════
doc.add_heading('Assessment and Recommendations', level=1)

doc.add_paragraph(
    'Based on the results of our investigation, the following assessment and '
    'recommendations are provided for the <<PROJECT NAME>> development.'
)

# H2: Foundation Design
doc.add_heading('Foundation Design', level=2)
doc.add_paragraph(
    'The site is considered suitable for conventional strip and pad footing '
    'construction. Footings should be founded at a minimum depth of 0.5m below '
    'finished surface level, bearing on natural stiff clay or better.'
)
doc.add_paragraph(
    'Recommended design parameters:'
)
items = [
    'Allowable bearing capacity: 100 kPa (serviceability) / 200 kPa (ultimate)',
    'Estimated settlement: <15mm (total), <10mm (differential)',
    'Site classification: Class M (moderately reactive) per AS 2870',
]
for item in items:
    doc.add_paragraph(item, style='List Bullet')

# H2: Earthworks
doc.add_heading('Earthworks', level=2)
doc.add_paragraph(
    'General site preparation should include stripping of topsoil and removal of '
    'any existing fill materials within the building footprint. Stripped areas '
    'should be proof-rolled prior to placement of controlled fill.'
)

# H3: Cut and Fill
doc.add_heading('Cut and Fill', level=3)
doc.add_paragraph(
    'Based on the proposed finished levels, cut depths of up to 1.5m and fill '
    'heights of up to 0.8m are anticipated. All fill should be placed in '
    'maximum 200mm loose layers and compacted to a minimum 95% Standard '
    'compactive effort (AS 1289.5.1.1).'
)

# H3: Excavation Conditions
doc.add_heading('Excavation Conditions', level=3)
doc.add_paragraph(
    'Excavation to the anticipated depths can generally be achieved using '
    'conventional earthmoving equipment. Rock-breaking or ripping may be required '
    'where moderately weathered siltstone is encountered at shallow depth.'
)

# H2: Pavement Design
doc.add_heading('Pavement Design', level=2)
doc.add_paragraph(
    'A preliminary pavement design has been prepared for the access road and '
    'car parking areas based on a design CBR of 3% and <<TRAFFIC CLASS>> traffic '
    'loading.'
)

table3 = doc.add_table(rows=4, cols=2)
table3.style = 'Table Grid'
table3.alignment = WD_TABLE_ALIGNMENT.CENTER
h3 = ['Layer', 'Thickness']
d3 = [
    ['Asphalt wearing course', '40mm'],
    ['Base course (Class 2 FCR)', '150mm'],
    ['Sub-base (Class 3 FCR)', '200mm'],
]
for i, h in enumerate(h3):
    cell = table3.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
for r, row_data in enumerate(d3):
    for c, val in enumerate(row_data):
        table3.rows[r + 1].cells[c].text = val

# H2: Drainage
doc.add_heading('Drainage Recommendations', level=2)
doc.add_paragraph(
    'Subsoil drainage should be installed around the perimeter of all footings '
    'and beneath any areas of fill exceeding 300mm depth. Agricultural drains '
    'should discharge to the stormwater system via appropriate connections.'
)

# ══════════════════════════════════════
# H1: Fee Estimate
# ══════════════════════════════════════
doc.add_heading('Fee Estimate', level=1)

doc.add_paragraph(
    'The following fee estimate is provided for the proposed scope of works. '
    'All amounts are in Australian Dollars and exclusive of GST unless noted.'
)

doc.add_paragraph('Senior Engineer: <<SENIOR HOURS>> hours @ <<SENIOR RATE>> / hr')
doc.add_paragraph('Project Engineer: <<PROJECT HOURS>> hours @ <<PROJECT RATE>> / hr')
doc.add_paragraph('Technician: <<TECH HOURS>> hours @ <<TECH RATE>> / hr')
doc.add_paragraph('')
doc.add_paragraph('Subtotal: <<$SUBTOTAL=SENIOR_HOURS*SENIOR_RATE+PROJECT_HOURS*PROJECT_RATE+TECH_HOURS*TECH_RATE>>')
doc.add_paragraph('GST (10%): <<$GST=SUBTOTAL*0.10>>')
doc.add_paragraph('')
p = doc.add_paragraph()
run = p.add_run('Total (incl. GST): <<$TOTAL=SUBTOTAL+GST>>')
run.bold = True
run.font.size = Pt(12)

# ══════════════════════════════════════
# H1: References
# ══════════════════════════════════════
doc.add_heading('References', level=1)

refs = [
    'AS 2870-2011: Residential slabs and footings',
    'AS 1289: Methods of testing soils for engineering purposes (various parts)',
    'AS 4133: Methods of testing rocks for engineering purposes (various parts)',
    'Geological Survey of Victoria, 1:63,360 Melbourne Map Sheet',
    'Previous Geotechnical Investigation Report, XYZ Consultants, June 2022',
    'Council Planning Scheme and Overlay Maps',
]
for ref in refs:
    doc.add_paragraph(ref, style='List Bullet')

# ══════════════════════════════════════
# H1: Appendices
# ══════════════════════════════════════
doc.add_heading('Appendices', level=1)

doc.add_heading('Appendix A — Borehole Logs', level=2)
doc.add_paragraph('Borehole logs BH01 to BH<<NUM BOREHOLES>> are presented on the following pages.')

doc.add_heading('Appendix B — Test Pit Logs', level=2)
doc.add_paragraph('Test pit logs TP01 to TP<<NUM TEST PITS>> are presented on the following pages.')

doc.add_heading('Appendix C — Laboratory Certificates', level=2)
doc.add_paragraph('NATA-accredited laboratory test certificates are enclosed.')

doc.add_heading('Appendix D — Site Plan', level=2)
doc.add_paragraph('Site plan showing investigation locations is enclosed.')

# ── Save ──
output = 'test_master.docx'
doc.save(output)
print(f'Created {output}')
print(f'  Headings: 7x H1, 13x H2, 5x H3')
print(f'  Placeholders: CLIENT NAME, PROJECT NAME, JOB NUMBER, DATE, etc.')
print(f'  Formulas: $SUBTOTAL, $GST, $TOTAL')
print(f'  Tables: 3')
print(f'  Lists: multiple bullet lists')
