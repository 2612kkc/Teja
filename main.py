from flask import Flask, request, render_template, send_file
from openpyxl import load_workbook
import io

app = Flask(__name__)

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        # Get form inputs
        work_name = request.form.get("WorkName", "").strip()
        nof = request.form.get("NOfg", "").strip()
        EstimatedCost = request.form.get("EstimatedCost", "").strip()
        ContractorName = request.form.get("ContractorName", "").strip()
        Place = request.form.get("Place", "").strip()
        EstimatedCost = request.form.get("EstimatedCost", "").strip()
        AdmSanction = request.form.get("AdmSanction", "").strip()
        TechSanction = request.form.get("TechSanction", "").strip()
        TenderPercent = request.form.get("TenderPercent", "").strip()
        D25 = request.form.get("D25", "").strip()
        D75 = request.form.get("D75", "").strip()
        GST = request.form.get("GST", "").strip()
        CompDATE = request.form.get("CompDATE", "").strip()
        DamageDelay = request.form.get("DamageDelay", "").strip()
        QualityControl = request.form.get("QualityControl", "").strip()
        NatureContract = request.form.get("NatureContract", "").strip()
        NoOfItem = request.form.get("NoOfItem", "").strip()
        Officer = request.form.get("Officer", "").strip()
        Dt = request.form.get("Dt", "").strip()
        EstimatedCostLess = request.form.get("EstimatedCostLess", "").strip()


        # Load template
        wb = load_workbook("template.xlsx")

        # Define placeholders
        placeholders = {
            "<<WorkName>>": work_name,
            "<<NOfg>>": nof,
            "<<EstimatedCost>>":EstimatedCost,
            "<<ContractorName>>":ContractorName,
            "<<Place>>":Place,
            "<<EstimatedCost>>":EstimatedCost,
            "<<AdmSanction>>":AdmSanction,
            "<<TechSanction>>":TechSanction,
            "<<TenderPercent>>":TenderPercent,
            "<<D25>>":D25,
            "<<D75>>":D75,
            "<<GST>>":GST,
            "<<CompDATE>>":CompDATE,
            "<<DamageDelay>>":DamageDelay,
            "<<QualityControl>>":QualityControl,
            "<<NatureContract>>":NatureContract,
            "<<NoOfItem>>":NoOfItem,
            "<<Officer>>":Officer,
            "<<Dt>>":Dt,
            "<<EstimatedCostLess>>":EstimatedCostLess

        }

        for sheet in wb.worksheets:
            # Handle merged cells first
            for merged in list(sheet.merged_cells.ranges):
                cell = sheet.cell(merged.min_row, merged.min_col)
                if isinstance(cell.value, str):
                    cell_val = cell.value.strip()
                    for ph, val in placeholders.items():
                        if ph in cell_val:
                            cell.value = cell_val.replace(ph, val)

            # Handle regular cells
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        cell_val = cell.value.strip()
                        for ph, val in placeholders.items():
                            if ph in cell_val:
                                cell.value = cell_val.replace(ph, val)

        # Save to memory
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="output.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    return render_template("form.html")


if __name__ == "__main__":
    app.run(debug=True)