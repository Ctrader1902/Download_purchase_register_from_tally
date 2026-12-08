from flask import Flask, render_template, request, jsonify, send_file
import requests
import pandas as pd
from datetime import datetime
import calendar
import io
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

TALLY_URL = "http://localhost:9000"
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
YEARS = [str(y) for y in range(2020, 2036)]

def get_month_date(month, year):
    month_number = MONTHS.index(month) + 1
    from_date = datetime(int(year), month_number, 1)
    last_day = calendar.monthrange(int(year), month_number)[1]
    to_date = datetime(int(year), month_number, last_day)
    return from_date.strftime("%Y%m%d"), to_date.strftime("%Y%m%d")

def generate_xml(from_date, to_date):
    return f"""
    <ENVELOPE>
      <HEADER>
        <VERSION>1</VERSION>
        <TALLYREQUEST>Export</TALLYREQUEST>
        <TYPE>Data</TYPE>
        <ID>CustomPurchaseRegister</ID>
      </HEADER>
      <BODY>
        <DESC>
          <STATICVARIABLES>
            <SVEXPORTFORMAT>$$SysName:HTML</SVEXPORTFORMAT>
            <SVFROMDATE>{from_date}</SVFROMDATE>
            <SVTODATE>{to_date}</SVTODATE>
          </STATICVARIABLES>
          <TDL>
            <TDLMESSAGE>
              <REPORT NAME="CustomPurchaseRegister"><FORMS>PurRegForm</FORMS></REPORT>
              <FORM NAME="PurRegForm"><PARTS>PurRegPart</PARTS></FORM>
              <PART NAME="PurRegPart">
                <LINES>PurRegTitle, PurRegLine</LINES>
                <REPEAT>PurRegLine : PurVchCollection</REPEAT>
                <SCROLLED>Vertical</SCROLLED>
              </PART>
              <LINE NAME="PurRegTitle">
                <FIELDS>FldDate, FldVchNo, FldRef, FldParty, FldGSTIN, FldGross, FldCGST, FldSGST, FldIGST</FIELDS>
                <LOCAL>Field: FldDate : Set as: "Date"</LOCAL>
                <LOCAL>Field: FldVchNo : Set as: "Vch No"</LOCAL>
                <LOCAL>Field: FldRef : Set as: "Supplier Inv No"</LOCAL>
                <LOCAL>Field: FldParty : Set as: "Particulars"</LOCAL>
                <LOCAL>Field: FldGSTIN : Set as: "GSTIN"</LOCAL>
                <LOCAL>Field: FldGross : Set as: "Gross Total"</LOCAL>
                <LOCAL>Field: FldCGST : Set as: "CGST"</LOCAL>
                <LOCAL>Field: FldSGST : Set as: "SGST"</LOCAL>
                <LOCAL>Field: FldIGST : Set as: "IGST"</LOCAL>
              </LINE>
              <LINE NAME="PurRegLine">
                <FIELDS>FldDate, FldVchNo, FldRef, FldParty, FldGSTIN, FldGross, FldCGST, FldSGST, FldIGST</FIELDS>
              </LINE>
              <FIELD NAME="FldDate"><SET>$Date</SET></FIELD>
              <FIELD NAME="FldVchNo"><SET>$VoucherNumber</SET></FIELD>
              <FIELD NAME="FldRef"><SET>$Reference</SET></FIELD>
              <FIELD NAME="FldParty"><SET>$PartyLedgerName</SET></FIELD>
              <FIELD NAME="FldGSTIN"><SET>$PartyGSTIN</SET></FIELD>
              <FIELD NAME="FldGross"><SET>$Amount</SET></FIELD>
              <FIELD NAME="FldCGST"><SET>$$FilterAmtTotal:AllLedgerEntries:IsCGST:$Amount</SET></FIELD>
              <FIELD NAME="FldSGST"><SET>$$FilterAmtTotal:AllLedgerEntries:IsSGST:$Amount</SET></FIELD>
              <FIELD NAME="FldIGST"><SET>$$FilterAmtTotal:AllLedgerEntries:IsIGST:$Amount</SET></FIELD>
              <COLLECTION NAME="PurVchCollection">
                <TYPE>Vouchers : VoucherType</TYPE>
                <CHILDOF>$$VchTypePurchase</CHILDOF>
                <BELONGSTO>Yes</BELONGSTO>
                <FETCH>Date, VoucherNumber, Reference, PartyLedgerName, PartyGSTIN, Amount, AllLedgerEntries.LedgerName, AllLedgerEntries.Amount</FETCH>
              </COLLECTION>
              <SYSTEM TYPE="Formulae" NAME="IsCGST">$LedgerName Contains "CGST"</SYSTEM>
              <SYSTEM TYPE="Formulae" NAME="IsSGST">$LedgerName Contains "SGST"</SYSTEM>
              <SYSTEM TYPE="Formulae" NAME="IsIGST">$LedgerName Contains "IGST"</SYSTEM>
            </TDLMESSAGE>
          </TDL>
        </DESC>
      </BODY>
    </ENVELOPE>
    """

def to_number(x):
    x = str(x).replace(",", "").replace("Dr", "").replace("Cr", "").strip()
    try:
        return abs(float(x)) if x else 0.0
    except ValueError:
        return 0.0

@app.route('/')
def index():
    return render_template('index.html', months=MONTHS, years=YEARS)

@app.route('/api/generate', methods=['POST'])
def generate_report():
    data = request.json
    start_month = data.get('start_month')
    start_year = data.get('start_year')
    end_month = data.get('end_month')
    end_year = data.get('end_year')

    if not all([start_month, start_year, end_month, end_year]):
        return jsonify({"error": "Please select both From and To dates."}), 400

    from_date, _ = get_month_date(start_month, start_year)
    _, to_date = get_month_date(end_month, end_year)

    if from_date > to_date:
        return jsonify({"error": "From Month cannot be later than To Month."}), 400

    try:
        # 1. Fetch from Tally
        response = requests.post(
            TALLY_URL,
            data=generate_xml(from_date, to_date).encode("utf-8"),
            headers={"Content-Type": "application/xml"},
            timeout=120
        )
        response.raise_for_status()
        html_data = response.text

        if not html_data.strip():
            return jsonify({"error": "Tally returned an empty response."}), 500

        # 2. Parse HTML
        soup = BeautifulSoup(html_data, "html.parser")
        rows = []
        for table in soup.find_all("table"):
            if table.find("table"):
                continue
            for tr in table.find_all("tr"):
                cells = tr.find_all(["td", "th"])
                row = [" ".join(c.get_text(" ", strip=True).split()) for c in cells]
                if any(row):
                    rows.append(row)

        header_idx = next((i for i, row in enumerate(rows) if "Date" in row and "Gross Total" in row), None)
        if header_idx is None:
            return jsonify({"error": "Could not find the header row in Tally report."}), 404

        header_row = rows[header_idx]
        keep_cols = [i for i, h in enumerate(header_row) if h]
        headers = [header_row[i] for i in keep_cols]

        data_rows = []
        for row in rows[header_idx + 1:]:
            row = row + [""] * (len(header_row) - len(row))
            values = [row[i] for i in keep_cols]
            if values != headers:
                data_rows.append(values)

        df = pd.DataFrame(data_rows, columns=headers)
        df["Date"] = pd.to_datetime(df["Date"], format="%d-%b-%y", errors="coerce")
        df = df.dropna(subset=["Date"]).reset_index(drop=True)

        if df.empty:
            return jsonify({"error": "No purchase vouchers found for the selected period."}), 404

        # 3. Process Data
        amount_cols = [c for c in ["Gross Total", "CGST", "SGST", "IGST"] if c in df.columns]
        for c in amount_cols:
            df[c] = df[c].apply(to_number)

        df["Taxable Value"] = df["Gross Total"] - df[["CGST", "SGST", "IGST"]].sum(axis=1)
        target_cols = ["Date", "Vch No", "Supplier Inv No", "Particulars", "GSTIN", "Taxable Value", "CGST", "SGST", "IGST", "Gross Total"]
        df = df[[col for col in target_cols if col in df.columns]]

        # 4. Generate Excel in Memory
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Purchase Register")
            ws = writer.sheets["Purchase Register"]
            last_row = ws.max_row
            thin = Side(style="thin", color="BFBFBF")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="17365D")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
            ws.row_dimensions[1].height = 22

            num_cols = [6, 7, 8, 9, 10]
            for r in range(2, last_row + 1):
                ws.cell(r, 1).number_format = "dd-mmm-yyyy"
                ws.cell(r, 1).alignment = Alignment(horizontal="center")
                for c in num_cols:
                    ws.cell(r, c).number_format = "#,##0.00;-#,##0.00;-"
                    ws.cell(r, c).alignment = Alignment(horizontal="right")
                for c in range(1, 11):
                    ws.cell(r, c).border = border

            total_row = last_row + 1
            ws.cell(total_row, 4, "TOTAL")
            for c in num_cols:
                col = get_column_letter(c)
                ws.cell(total_row, c, f"=SUM({col}2:{col}{last_row})")
                ws.cell(total_row, c).number_format = "#,##0.00"
                ws.cell(total_row, c).alignment = Alignment(horizontal="right")
            for c in range(1, 11):
                cell = ws.cell(total_row, c)
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="DCE6F1")
                cell.border = border

            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:J{last_row}"
            for col, w in {"A": 13, "B": 22, "C": 20, "D": 40, "E": 20, "F": 16, "G": 14, "H": 14, "I": 14, "J": 16}.items():
                ws.column_dimensions[col].width = w

        output.seek(0)
        filename = f"Purchase_Register_{start_month}_{start_year}_to_{end_month}_{end_year}.xlsx"
        
        return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=filename)

    except requests.exceptions.ConnectionError:
        return jsonify({"error": "Unable to connect to Tally. Ensure Tally is running and HTTP port 9000 is enabled."}), 503
    except Exception as e:
        return jsonify({"error": str(e)}), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)