import io
import re
from datetime import datetime
import pandas as pd
from flask import Flask, render_template, request, send_file

app = Flask(__name__)
# Render requires a secret key for secure post handling
app.secret_key = "ClaimSecureProductionKey2026" 

# Master authentication passkey
MASTER_PASSWORD = "ClaimSecure2026" 

def parse_bs_date_to_days(date_str):
    if not date_str: return 0
    parts = [int(x) for x in re.findall(r'\d+', date_str)]
    if len(parts) != 3: raise ValueError("Invalid date format")
    year, month, day = parts
    return (year * 365.25) + (month * 30.4) + day

def calculate_vehicle_metrics(doi_bs, doa_bs):
    try:
        days_doi = parse_bs_date_to_days(doi_bs)
        days_doa = parse_bs_date_to_days(doa_bs)
        years = (days_doa - days_doi) / 365.25
    except Exception:
        return "Calculation Error", 0, 0, 0, 50
    if years < 0: return "Invalid Date Order", 0, 0, 0, 50
    if years < 0.5:     return "Less than 6 months", 0, 0, 0, 50
    elif years < 1.0:   return "6 months-1 year", 5, 5, 0, 50
    elif years < 2.0:   return "1 year-2 years", 10, 10, 0, 50
    elif years < 3.0:   return "2 years-3 years", 15, 15, 0, 50
    elif years < 4.0:   return "3 years-4 years", 25, 25, 0, 50
    elif years < 5.0:   return "4 years-5 years", 35, 35, 0, 50
    elif years <= 10.0: return "5 years-10 years", 40, 40, 0, 50
    else:               return "More than 10 years", 50, 50, 0, 50

@app.route('/', methods=['GET', 'POST'])
def index():
    # Lazy load openpyxl styles to reduce initial boot times on Render
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

    age_bracket = None
    rate_m, rate_p, rate_g, rate_r = 0, 0, 0, 50
    error_msg = None
    
    # 1. Capture credentials passed from your OLD website's login form submission
    # Change 'password' if your old form's input name attribute is different (e.g., name="login_pass")
    password_attempt = request.form.get('password', '')

    # Catching initial entry redirect from the old login portal
    if request.method == 'POST' and not request.form.get('action'):
        if password_attempt != MASTER_PASSWORD:
            return """
            <script>
                alert('Access Denied: Invalid credentials routed to Assessment Portal.');
                window.history.back();
            </script>
            """

    # 2. Standard operational data capture for calculations
    doi_val = request.form.get('doi', '')
    doa_val = request.form.get('doa', '')
    case_no = request.form.get('case_no', '')
    case_name = request.form.get('case_name', '')
    surveyor = request.form.get('surveyor', '')

    if request.method == 'POST':
        action = request.form.get('action')
        
        if doi_val and doa_val:
            age_bracket, rate_m, rate_p, rate_g, rate_r = calculate_vehicle_metrics(doi_val, doa_val)

        if action == 'download':
            entered_password = request.form.get('inner_password', '') # checked at file extraction step inside dashboard
            if entered_password != MASTER_PASSWORD:
                error_msg = "Access Denied: Invalid report generation password."
            else:
                file = request.files.get('file')
                if not file or file.filename == '':
                    error_msg = "Please select a valid parts Excel file first."
                else:
                    df = pd.read_excel(file)
                    df.columns = df.columns.str.strip().str.lower().str.replace(' ', '_')
                    
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Assessment Sheet"
                    ws.views.sheetView[0].showGridLines = True
                    
                    font_main = Font(name='Arial', size=10)
                    font_bold = Font(name='Arial', size=10, bold=True)
                    font_heading = Font(name='Arial', size=11, bold=True)
                    
                    fill_green = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
                    fill_yellow = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
                    fill_blue = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')
                    
                    border_thin = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
                    border_double = Border(top=Side(style="thin"), bottom=Side(style="double"))
                    fmt_currency = '"Rs. "#,##0.00'
                    
                    ws['B2'], ws['C2'] = "Case No:", case_no
                    ws['B3'], ws['C3'] = "Case Name:", case_name
                    ws['B4'], ws['C4'] = "Surveyor Name:", surveyor
                    ws['M2'], ws['N2'] = "DOI (B.S.):", doi_val.replace('-', '.')
                    ws['M3'], ws['N3'] = "DOA (B.S.):", doa_val.replace('-', '.')
                    ws['M4'], ws['N4'] = "Time Category:", age_bracket
                    
                    for r_meta in [2, 3, 4]:
                        for col_idx in [2, 3, 13, 14]:
                            cell = ws.cell(row=r_meta, column=col_idx)
                            cell.font = font_bold if col_idx in [2, 13] else font_main
                            cell.fill = fill_blue

                    ws.append([]); ws.append([])

                    groups = {
                        'M': ('1.1. Metallic Items', 'I', rate_m / 100),
                        'P': ('1.2. Plastic Items', 'II', rate_p / 100),
                        'G': ('1.3. Glass Items', 'III', rate_g / 100),
                        'R': ('1.4. Rubber Items', 'IV', rate_r / 100)
                    }
                    sn = 1
                    subtotal_row_formulas = []

                    for code, (title, label, target_rate) in groups.items():
                        if 'type' not in df.columns: continue
                        sub_df = df[df['type'].str.upper() == code]
                        if sub_df.empty: continue
                        
                        ws.append([])
                        ws.append(["", title])
                        ws.cell(row=ws.max_row, column=2).font = font_heading
                        ws.cell(row=ws.max_row, column=2).fill = fill_green
                        
                        r_head1 = ws.max_row + 1
                        ws.cell(row=r_head1, column=5, value="Claimed").font = font_bold
                        ws.cell(row=r_head1, column=8, value="Assessed").font = font_bold
                        ws.merge_cells(start_row=r_head1, start_column=5, end_row=r_head1, end_column=6)
                        ws.merge_cells(start_row=r_head1, start_column=8, end_row=r_head1, end_column=9)
                        ws.cell(row=r_head1, column=5).alignment = Alignment(horizontal="center")
                        ws.cell(row=r_head1, column=8).alignment = Alignment(horizontal="center")
                        
                        headers = ["S. N", "Description", "Qty", "Unit", "Rate", "Amount", "Qty", "Rate", "Amount", "Remarks", "Bill No."]
                        ws.append(headers)
                        r_head2 = ws.max_row
                        for col in range(1, 12):
                            ws.cell(row=r_head2, column=col).font = font_bold
                            ws.cell(row=r_head2, column=col).border = border_thin
                            
                        start_row = ws.max_row + 1
                        for _, row in sub_df.iterrows():
                            base_price = float(row.get('price', 0))
                            item_name = row.get('name', 'Unknown Item')
                            raw_unit = row.get('unit', '')
                            item_unit = str(raw_unit).strip() if pd.notna(raw_unit) and str(raw_unit).strip() != "" else "Pcs"
                            
                            raw_qty = row.get('qty', row.get('quantity', 1))
                            try: qty = float(raw_qty) if pd.notna(raw_qty) else 1.0
                            except ValueError: qty = 1.0
                            
                            r = ws.max_row + 1
                            ws.append([sn, item_name, qty, item_unit, base_price, f"=C{r}*E{r}", qty, base_price, f"=G{r}*H{r}", "", ""])
                            
                            ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
                            ws.cell(row=r, column=3).alignment = Alignment(horizontal="center")
                            ws.cell(row=r, column=4).alignment = Alignment(horizontal="center")
                            ws.cell(row=r, column=7).alignment = Alignment(horizontal="center")
                            
                            for c in [5, 6, 8, 9]: ws.cell(row=r, column=c).number_format = fmt_currency
                            for c in range(1, 12):
                                ws.cell(row=r, column=c).font = font_main
                                ws.cell(row=r, column=c).border = border_thin
                            sn += 1
                            
                        end_row = ws.max_row
                        
                        ws.append(["", "", "", "", "", "", "", "Total", f"=SUM(I{start_row}:I{end_row})"])
                        r_tot = ws.max_row
                        ws.append(["", "", "", "", "", "", "", f"Less: Depreciation @ {int(target_rate*100)}%", f"=I{r_tot}*{target_rate}", age_bracket])
                        r_dep = ws.max_row
                        ws.append(["", "", "", "", "", "", "", "Amount after Depreciation", f"=I{r_tot}-I{r_dep}"])
                        r_int = ws.max_row
                        
                        s_rate = 0.10 if code in ['M', 'P'] else 0.00
                        ws.append(["", "", "", "", "", "", "", f"Less: Salvage @ {int(s_rate*100)}%", f"=I{r_tot}*{s_rate}"])
                        r_sal = ws.max_row
                        ws.append(["", "", "", "", "", "", "", f"Sub-Total ({label})", f"=I{r_int}-I{r_sal}"])
                        r_sub = ws.max_row
                        subtotal_row_formulas.append(f"I{r_sub}")
                        
                        for r_idx in [r_tot, r_dep, r_int, r_sal, r_sub]:
                            ws.cell(row=r_idx, column=8).font = font_bold
                            ws.cell(row=r_idx, column=8).alignment = Alignment(horizontal="right")
                            ws.cell(row=r_idx, column=9).font = font_bold
                            ws.cell(row=r_idx, column=9).number_format = fmt_currency
                        
                        ws.cell(row=r_dep, column=10).font = font_main
                        ws.cell(row=r_sub, column=8).fill = fill_yellow
                        ws.cell(row=r_sub, column=9).fill = fill_yellow
                        ws.cell(row=r_sub, column=9).border = border_double
                        ws.append([])

                    if subtotal_row_formulas:
                        ws.append([])
                        ws.append(["", "", "", "", "", "", "", "FINAL ASSESSMENT SUMMARY"])
                        r_title = ws.max_row
                        ws.cell(row=r_title, column=8).font = Font(name='Arial', size=11, bold=True, underline="single")
                        ws.cell(row=r_title, column=8).alignment = Alignment(horizontal="left")
                        
                        gross_formula = "=" + "+".join(subtotal_row_formulas)
                        ws.append(["", "", "", "", "", "", "", "Gross Assessed Part Value Total:", gross_formula])
                        r_gross = ws.max_row
                        ws.append(["", "", "", "", "", "", "", "Add: 13% Value Added Tax (VAT):", f"=I{r_gross}*0.13"])
                        r_vat = ws.max_row
                        ws.append(["", "", "", "", "", "", "", "Grand Total:", f"=I{r_gross}+I{r_vat}"])
                        r_grand = ws.max_row

                        for r_idx in [r_gross, r_vat, r_grand]:
                            ws.cell(row=r_idx, column=8).font = font_bold
                            ws.cell(row=r_idx, column=8).alignment = Alignment(horizontal="right")
                            ws.cell(row=r_idx, column=9).font = font_bold
                            ws.cell(row=r_idx, column=9).number_format = fmt_currency

                        ws.cell(row=r_grand, column=8).fill = fill_green
                        ws.cell(row=r_grand, column=9).fill = fill_green
                        ws.cell(row=r_grand, column=9).border = border_double

                    col_widths = {'A': 6, 'B': 32, 'C': 8, 'D': 10, 'E': 14, 'F': 15, 'G': 8, 'H': 32, 'I': 18, 'J': 20, 'K': 12}
                    for col, width in col_widths.items():
                        ws.column_dimensions[col].width = width

                    output = io.BytesIO()
                    wb.save(output)
                    output.seek(0)
                    safe_case = re.sub(r'[^A-Za-z0-9_]', '', case_no) if case_no else "New"
                    return send_file(output, as_attachment=True, download_name=f"Assessment_{safe_case}_{datetime.now().strftime('%Y%m%d')}.xlsx", mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    return render_template(
        'index.html', age_bracket=age_bracket, rate_m=rate_m, rate_p=rate_p, 
        rate_g=rate_g, rate_r=rate_r, doi=doi_val, doa=doa_val, 
        case_no=case_no, case_name=case_name, surveyor=surveyor, error_msg=error_msg
    )

if __name__ == '__main__':
    app.run(debug=True)