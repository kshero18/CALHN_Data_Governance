"""Regenerate the Power BI summary and its PDF companion for the bundled workbook."""
from copy import deepcopy
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import load_workbook
from reportlab.lib.colors import HexColor
from reportlab.pdfgen.canvas import Canvas

from audit_complaints import SOURCE, audit_details, compare_counts, write_comparison

ROOT = Path(__file__).resolve().parent
PBIX = ROOT / "CALHN_Data_Governance.pbix"
YEARS = ("2022-23", "2023-24")
GROUPS = {
    "Complaint counts": [
        "Complaint subcategories", "Numeric complaint counts", "Complaint counts marked N/A",
        "Blank complaint counts", "Sum of numeric complaint counts", "Published complaint total",
        "Complaint total difference",
    ],
    "Feedback comments": [
        "Positive feedback comments", "Negative feedback comments",
        "Positive and negative feedback comments combined", "Published feedback-comment total",
        "Feedback total difference",
    ],
}
TITLE = "CALHN public complaints and feedback"
COMPARISON_TITLE = "Comparable complaint subcategories"


def reconciliation_notes(results):
    notes = ["N/A preserves the original source label. Its meaning is unspecified."]
    for year, findings in results.items():
        difference = findings["Feedback total difference"]
        if difference:
            notes.append(f"{year}: the published feedback total differs from positive and negative combined by {difference:+,}.")
    notes.append("Complaint counts and feedback comments are separate measures.")
    return notes


def comparison_summary(rows):
    comparable = [row for row in rows if row[4] is not None]
    return f"{len(comparable)} of {len(rows)} subcategories have numeric counts for both years."


def textbox(name, x, y, width, height, lines, size, bold=False):
    position = dict(x=x, y=y, width=width, height=height, z=y + x, tabOrder=y + x)
    paragraphs = [{"textRuns": [{"value": line, "textStyle": {
        "fontSize": f"{size}pt", "fontWeight": "bold" if bold else "normal",
    }}]} for line in lines]
    config = {"name": name, "layouts": [{"id": 0, "position": position}],
              "singleVisual": {"visualType": "textbox", "objects": {
                  "general": [{"properties": {"paragraphs": paragraphs}}]}}}
    return {**position, "filters": "[]", "config": json.dumps(config)}


def write_power_bi(results, comparison, target):
    with ZipFile(PBIX) as source, ZipFile(target, "w") as output:
        layout = json.loads(source.read("Report/Layout").decode("utf-16le"))
        summary = deepcopy(layout["sections"][0])
        visuals = [textbox("auditTitle", 20, 10, 1220, 62, [TITLE], 29, True)]
        y = 80
        for group, labels in GROUPS.items():
            visuals.append(textbox("heading" + str(y), 20, y, 680, 44, [group], 20, True))
            for index, year in enumerate(YEARS):
                x = 790 + index * 220
                visuals.append(textbox("year" + str(x + y), x, y, 200, 44, [year], 20, True))
            y += 44
            visuals.append(textbox("labels" + str(y), 20, y, 750, 32 * len(labels), labels, 16))
            for index, year in enumerate(YEARS):
                x = 790 + index * 220
                values = [f"{results[year][label]:,}" for label in labels]
                visuals.append(textbox("values" + str(x + y), x, y, 190, 32 * len(labels), values, 16))
            y += 32 * len(labels)
        visuals.append(textbox("auditNotes", 20, y, 1230, 135, reconciliation_notes(results), 14))
        summary.update(displayName="Annual reconciliation", ordinal=0, visualContainers=visuals)
        detail = next(page for page in layout["sections"] if page["displayName"] == "Complaint Distribution")
        detail["ordinal"] = 1
        paired = [row for row in comparison if row[4] is not None]
        columns = [
            ("Subcategory", 30, 485, [row[1] for row in paired]),
            (YEARS[0], 525, 195, [f"{row[2]:,}" for row in paired]),
            (YEARS[1], 735, 195, [f"{row[3]:,}" for row in paired]),
            ("Count change", 945, 285, [f"{row[4]:+,}" for row in paired]),
        ]
        comparison_visuals = [
            textbox("comparisonTitle", 30, 16, 1200, 58, [COMPARISON_TITLE], 29, True),
            textbox("coverage", 30, 80, 1200, 44, [comparison_summary(comparison)], 16),
        ]
        for label, x, width, values in columns:
            comparison_visuals += [
                textbox(f"comparisonHeading{x}", x, 150, width, 45, [label], 17, True),
                textbox(f"comparisonValues{x}", x, 205, width, 370, values, 19),
            ]
        comparison_visuals.append(textbox("comparisonNotes", 30, 620, 1200, 70, [
            "Changes are in reported counts. N/A and blank cells are excluded from these differences.",
            "The source provides no activity denominator for complaint rates.",
        ], 15))
        comparison_page = deepcopy(summary)
        comparison_page.update(id=2, name="ReportSectionCategoryComparison", displayName="Comparable subcategories",
                               ordinal=2, visualContainers=comparison_visuals)
        layout["sections"] = [summary, detail, comparison_page]
        config = json.loads(layout["config"])
        config["activeSectionIndex"] = 0
        layout["config"] = json.dumps(config)
        for entry in source.infolist():
            if entry.filename == "SecurityBindings":
                continue  # The original binding belongs to the previous report layout.
            data = source.read(entry)
            if entry.filename == "Report/Layout":
                data = json.dumps(layout, ensure_ascii=False).encode("utf-16le")
            elif entry.filename == "[Content_Types].xml":
                data = data.replace(b'<Override PartName="/SecurityBindings" ContentType="" />', b'')
            output.writestr(entry, data)


def write_pdf(results, comparison, target):
    pdf = Canvas(str(target), pagesize=(800, 720), invariant=True)
    pdf.setTitle(TITLE)
    pdf.setFillColor(HexColor("#153846"))
    pdf.setFont("Helvetica-Bold", 25)
    pdf.drawString(40, 665, TITLE)
    pdf.setFont("Helvetica", 12)
    pdf.drawString(40, 639, "Independent review of the published annual aggregates")
    y = 598
    for group, labels in GROUPS.items():
        pdf.setFont("Helvetica-Bold", 14)
        pdf.drawString(40, y, group)
        for index, year in enumerate(YEARS):
            pdf.drawRightString(585 + index * 150, y, year)
        y -= 24
        for label in labels:
            pdf.setFont("Helvetica-Bold" if label.endswith("difference") else "Helvetica", 12)
            pdf.drawString(40, y, label)
            for index, year in enumerate(YEARS):
                pdf.drawRightString(585 + index * 150, y, f"{results[year][label]:,}")
            y -= 23
        y -= 21
    pdf.setFont("Helvetica", 11)
    for note in reconciliation_notes(results):
        pdf.drawString(40, y, note)
        y -= 19
    pdf.drawString(40, 45, "Source: Central Adelaide Local Health Network annual public complaints workbook, 2022-23 and 2023-24.")
    pdf.showPage()

    pdf.setFillColor(HexColor("#153846"))
    pdf.setFont("Helvetica-Bold", 25)
    pdf.drawString(40, 665, COMPARISON_TITLE)
    pdf.setFont("Helvetica", 12)
    pdf.drawString(40, 639, comparison_summary(comparison))
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawString(52, 591, "Subcategory")
    for x, label in zip((445, 575, 735), (*YEARS, "Count change")):
        pdf.drawRightString(x, 591, label)
    y = 561
    for i, (_, subcategory, earlier, later, change) in enumerate(row for row in comparison if row[4] is not None):
        if i % 2 == 0:
            pdf.setFillColor(HexColor("#E9F3F4"))
            pdf.rect(40, y - 8, 720, 29, fill=1, stroke=0)
        pdf.setFillColor(HexColor("#153846"))
        pdf.setFont("Helvetica", 12)
        pdf.drawString(52, y, subcategory)
        pdf.drawRightString(445, y, f"{earlier:,}")
        pdf.drawRightString(575, y, f"{later:,}")
        pdf.setFont("Helvetica-Bold", 12)
        pdf.drawRightString(735, y, f"{change:+,}")
        y -= 31
    pdf.setFont("Helvetica", 11)
    pdf.drawString(40, 185, "Counts marked N/A or left blank are excluded from the changes above.")
    pdf.drawString(40, 166, "Counts describe reported volumes. Complaint rates require an activity denominator.")
    pdf.drawString(40, 45, "Source: Central Adelaide Local Health Network annual public complaints workbook, 2022-23 and 2023-24.")
    pdf.save()


def main():
    workbook = load_workbook(SOURCE, read_only=True, data_only=True)
    try:
        audits = [audit_details(workbook[f"{year} Complaints"]) for year in YEARS]
    finally:
        workbook.close()
    results = {year: audit for year, (audit, _) in zip(YEARS, audits)}
    comparison = compare_counts(audits[0][1], audits[1][1])
    with TemporaryDirectory(dir=ROOT) as directory:
        report = Path(directory) / PBIX.name
        preview = report.with_suffix(".pdf")
        comparison_csv = report.with_name("subcategory_comparison.csv")
        write_power_bi(results, comparison, report)
        write_pdf(results, comparison, preview)
        write_comparison(comparison_csv, YEARS, comparison)
        report.replace(PBIX)
        preview.replace(PBIX.with_suffix(".pdf"))
        comparison_csv.replace(ROOT / comparison_csv.name)


if __name__ == "__main__":
    main()
