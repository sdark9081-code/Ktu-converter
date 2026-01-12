from flask import Flask, render_template_string, request, send_file
import pandas as pd
import PyPDF2
import re
import io
from collections import Counter, defaultdict
from datetime import datetime

app = Flask(__name__)

# --- CONFIGURATION / BRANDING ---
COLLEGE_NAME = "APJ Abdul Kalam Technological University"
COURSE_MAP = {
    "CST302": "Compiler Design", "CST304": "Computer Graphics",
    "CST306": "Algorithm Analysis", "MCN301": "Disaster Management"
}

# --- KTU 2024 SCHEME OFFICIAL GRADE POINTS ---
GRADE_POINTS = {
    'S': 10, 'O': 10, 'A+': 9, 'A': 8.5, 'B+': 8, 'B': 7.5, 
    'C+': 7, 'C': 6.5, 'D': 6, 'P': 5.5, 'F': 0, 'FE': 0, 'I': 0
}

CREDIT_DB = {
    "GBMAT101": 3, "GBMAT102": 3, "GAPHT121": 4, "GACYT122": 3, 
    "GXEST103": 3, "GXEST104": 3, "UCEST105": 4, "GXESL106": 1, 
    "UCSEM129": 2, "UCHUT128": 0, "GAPHL123": 1, "GACYL124": 1,
    "GXESL125": 1, "GXESL126": 1, "UCHUT127": 1,
    "GBMAT201": 3, "GBMAT202": 3, "GBMAT203": 3, "GBMAT204": 3,
    "UCHUT226": 3, "UCHUT227": 3, "UCSEM228": 2, "UCSEM229": 2
}

def get_2024_credits(code):
    if code in CREDIT_DB: return CREDIT_DB[code]
    if 'L' in code: return 1.5
    if 'P' in code: return 4.0
    if 'H' in code: return 4.0
    return 3.0

def calculate_stats(df_input, courses, p_grades, f_grades):
    stats = []
    metrics = ["Pass Percentage", "Pass Count", "Fail Count", "No of O/S grades", "No of A+ grades", "No of A grades", "No of B+ grades", "No of B grades", "No of C+ grades", "No of C grades", "No of D grades", "No of P grades", "No of F grades"]
    for metric in metrics:
        res_row = [metric]
        for col in courses:
            col_data = df_input[col].astype(str).tolist()
            p = sum(1 for v in col_data if v in p_grades)
            f = sum(1 for v in col_data if v in f_grades)
            if metric == "Pass Percentage":
                res_row.append(f"{(p/(p+f)*100):.2f}%" if (p+f)>0 else "0%")
            elif metric == "Pass Count": res_row.append(p)
            elif metric == "Fail Count": res_row.append(f)
            else:
                target = 'O' if 'O/S' in metric else metric.split(" ")[2]
                res_row.append(col_data.count(target) + (col_data.count('S') if target == 'O' else 0))
        stats.append(res_row)
    return stats

def convert_pdf_to_excel(files):
    output = io.BytesIO()
    cgpa_tracker = defaultdict(lambda: {"points": 0, "credits": 0})
    
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        for file in files:
            text = ""
            reader = PyPDF2.PdfReader(file)
            for page in reader.pages: text += page.extract_text() + "\n"

            dept_pattern = r"([A-Z &]+)\[Full Time\]"
            batches = list(re.finditer(dept_pattern, text))
            
            for i in range(len(batches)):
                start = batches[i].start()
                end = batches[i+1].start() if i+1 < len(batches) else len(text)
                dept_name = batches[i].group(1).strip()
                content = text[start:end]

                courses = list(dict.fromkeys(re.findall(r"\b([A-Z]{2,3}\d{3})\b", content.split("Register No")[0])))
                reg_pattern = r"\b([A-Z]{3})(\d{2})([A-Z]{2})(\d{3})\b|\b(L)([A-Z]{3})(\d{2})([A-Z]{2})(\d{3})\b"
                all_regs = re.findall(reg_pattern, content)
                
                years = [m[1] if m[1] else m[6] for m in all_regs if (m[1] or m[6])]
                if not years: continue
                reg_yr = Counter(years).most_common(1)[0][0]

                students = []
                p_list, f_list = {'S','O','A+','A','B+','B','C+','C','D','P'}, {'F','FE','I'}

                for m in all_regs:
                    reg_no = f"{m[0]}{m[1]}{m[2]}{m[3]}" if m[0] else f"{m[4]}{m[5]}{m[6]}{m[7]}{m[8]}"
                    is_reg = (not m[4] and m[1] == reg_yr) or (m[4] and m[6] == str(int(reg_yr) + 1))
                    
                    row = {"Register No": reg_no, "Is_Regular": is_reg, "W_Points": 0, "Total_Cred": 0, "Arrears": 0}
                    start_p = content.find(reg_no)
                    chunk = content[start_p:start_p+600] 
                    grades = re.findall(r"([A-Z]{2,3}\d{3})\s*\(([^)]+)\)", chunk)
                    
                    for c, g in grades:
                        if c in courses:
                            gv = g.strip()
                            row[c] = gv
                            cred = get_2024_credits(c)
                            row["W_Points"] += (GRADE_POINTS.get(gv, 0) * cred)
                            row["Total_Cred"] += cred
                            if gv in f_list: row["Arrears"] += 1
                    
                    sgpa = round(row["W_Points"] / row["Total_Cred"], 2) if row["Total_Cred"] > 0 else 0
                    row["SGPA"] = sgpa
                    students.append(row)
                    cgpa_tracker[reg_no]["points"] += row["W_Points"]; cgpa_tracker[reg_no]["credits"] += row["Total_Cred"]

                df = pd.DataFrame(students)
                for c in courses: df[c] = df[c] if c in df.columns else ""
                df_regular = df[df["Is_Regular"] == True]
                toppers = df_regular.sort_values(by=["SGPA", "Register No"], ascending=[False, True]).head(3)
                
                sheet_name = (file.filename.split('.')[0] + "_" + dept_name[:10])[:31]
                wb, ws = writer.book, writer.book.add_worksheet(sheet_name)
                
                f_border = wb.add_format({'border': 1, 'align': 'center'})
                f_fail = wb.add_format({'border': 1, 'font_color': 'red', 'bold': True, 'align': 'center'})
                f_head = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#34495e', 'font_color': 'white', 'align': 'center'})
                f_title = wb.add_format({'bold': True, 'bg_color': '#2980b9', 'font_color': 'white', 'align': 'center', 'font_size': 16})
                f_sec = lambda c: wb.add_format({'bold': True, 'border': 1, 'bg_color': c, 'font_color': 'white', 'align': 'center'})

                ws.set_column(0, 0, 30); ws.set_column(1, 40, 10)
                
                # FIXED FREEZE: Only locks the header row for student data
                ws.freeze_panes(4, 1)

                ws.merge_range(0, 0, 0, len(courses)+1, COLLEGE_NAME, f_title)
                ws.merge_range(1, 0, 1, len(courses)+1, f"2024 SCHEME - {dept_name}", wb.add_format({'bold':True, 'bg_color':'#f59e0b', 'align':'center'}))
                
                row_idx = 3
                for col_num, value in enumerate(["Register No"] + courses + ["SGPA"]): ws.write(row_idx, col_num, value, f_head)
                for _, row in df.iterrows():
                    row_idx += 1; ws.write(row_idx, 0, row["Register No"], f_border)
                    for ci, col_name in enumerate(courses, 1):
                        val = str(row[col_name]) if pd.notna(row[col_name]) else ""
                        ws.write(row_idx, ci, val, f_fail if val == "F" else f_border)
                    ws.write(row_idx, len(courses)+1, row["SGPA"], wb.add_format({'bold':True,'border':1,'bg_color':'#fef08a'}))

                # ANALYSIS SECTIONS
                for t, d, c in [("ALL STUDENTS PERFORMANCE", df, '#e67e22'), ("REGULAR BATCH PERFORMANCE", df_regular, '#27ae60')]:
                    row_idx += 2 # Added extra space to separate sections
                    ws.merge_range(row_idx, 0, row_idx, len(courses), t, f_sec(c))
                    row_idx += 1; stats = calculate_stats(d, courses, p_list, f_list)
                    for r in stats:
                        for ci, v in enumerate(r): ws.write(row_idx, ci, str(v), f_border)
                        row_idx += 1

                row_idx += 2
                ws.merge_range(row_idx, 0, row_idx, 2, "TOP 3 TOPPERS (SGPA)", f_sec('#8e44ad'))
                row_idx += 1
                for r, (_, tr) in enumerate(toppers.iterrows(), 1):
                    ws.write(row_idx, 0, f"Rank {r}", f_border); ws.write(row_idx, 1, tr["Register No"], f_border); ws.write(row_idx, 2, tr["SGPA"], f_border); row_idx += 1

                row_idx += 2
                ws.merge_range(row_idx, 0, row_idx, 12, "DETAILED SUBJECT ANALYSIS", f_sec('#d35400'))
                row_idx += 1; h = ["Code", "Course Name", "Pass %", "O", "A+", "A", "B+", "B", "C+", "C", "D", "P", "F"]
                for ci, hv in enumerate(h): ws.write(row_idx, ci, hv, f_head)
                for col in courses:
                    row_idx += 1; cd = df_regular[col].astype(str).tolist()
                    p = sum(1 for v in cd if v in p_list); t = p + sum(1 for v in cd if v in f_list)
                    ws.write(row_idx, 0, col, f_border); ws.write(row_idx, 1, COURSE_MAP.get(col, "N/A"), f_border)
                    ws.write(row_idx, 2, f"{(p/t*100):.2f}%" if t>0 else "0%", f_border)
                    for i, g in enumerate(['O','A+','A','B+','B','C+','C','D','P','F'], 3): ws.write(row_idx, i, cd.count(g) + (cd.count('S') if g=='O' else 0), f_border)

                row_idx += 2; ws.merge_range(row_idx, 0, row_idx, 1, "REMEDIAL TRACKER", f_sec('#c0392b'))
                crit = df_regular[df_regular["Arrears"] >= 3]["Register No"].tolist(); supp = df_regular[(df_regular["Arrears"] > 0) & (df_regular["Arrears"] < 3)]["Register No"].tolist()
                row_idx += 1; ws.write(row_idx, 0, "Critical (3+ Fails)", f_head); ws.write(row_idx, 1, ", ".join(crit) if crit else "None", f_border)
                row_idx += 1; ws.write(row_idx, 0, "Needs Support (1-2 Fails)", f_head); ws.write(row_idx, 1, ", ".join(supp) if supp else "None", f_border)

        cgpa_ws = writer.book.add_worksheet("CGPA_DASHBOARD")
        cgpa_ws.set_column(0, 3, 25); h_style = wb.add_format({'bold':True, 'bg_color':'#1e3a8a', 'font_color':'white', 'border':1, 'align':'center'})
        cgpa_ws.merge_range(0, 0, 0, 3, "GLOBAL CGPA TRACKER (KTU 2024 SCHEME)", h_style)
        for i, h in enumerate(["Register No", "Total Credits Earned", "Weighted Points", "Current CGPA"]): cgpa_ws.write(2, i, h, h_style)
        row_i = 3
        for r_no, data in sorted(cgpa_tracker.items()):
            cgpa = round(data["points"] / data["credits"], 2) if data["credits"] > 0 else 0
            cgpa_ws.write(row_i, 0, r_no, f_border); cgpa_ws.write(row_i, 1, data["credits"], f_border)
            cgpa_ws.write(row_i, 2, data["points"], f_border); cgpa_ws.write(row_i, 3, cgpa, wb.add_format({'bold':True, 'bg_color':'#dcfce7', 'border':1, 'align':'center'})); row_i += 1
    output.seek(0); return output

@app.route('/', methods=['GET', 'POST'])
def home():
    if request.method == 'POST': 
        return send_file(convert_pdf_to_excel(request.files.getlist('file')), as_attachment=True, download_name="Official_KTU_Analysis.xlsx")
    
    return render_template_string('''
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>KTU Result Engine Pro</title>
        <style>
            :root { --primary: #3498db; --success: #1abc9c; --bg: #0f172a; --glass: rgba(255, 255, 255, 0.05); }
            body { font-family: 'Inter', system-ui, sans-serif; background: var(--bg); color: #fff; margin: 0; display: flex; justify-content: center; align-items: center; min-height: 100vh; padding: 20px; box-sizing: border-box; }
            .card { background: var(--glass); border: 1px solid rgba(255, 255, 255, 0.1); padding: 2.5rem 1.5rem; border-radius: 28px; text-align: center; width: 100%; max-width: 480px; box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5); backdrop-filter: blur(16px); }
            h1 { background: linear-gradient(45deg, var(--primary), var(--success)); -webkit-background-clip: text; -webkit-text-fill-color: transparent; font-size: clamp(1.5rem, 6vw, 2.2rem); font-weight: 800; margin: 0.5rem 0; }
            .badge { background: #f59e0b; color: #000; padding: 4px 14px; border-radius: 99px; font-weight: 800; font-size: 0.7rem; display: inline-block; margin-bottom: 1rem; }
            .upload-box { border: 2px dashed rgba(52, 152, 219, 0.4); border-radius: 20px; padding: 2.5rem 1rem; margin: 1.5rem 0; cursor: pointer; transition: all 0.3s ease; background: rgba(52, 152, 219, 0.03); }
            .upload-box:hover { border-color: var(--primary); background: rgba(52, 152, 219, 0.08); }
            .btn { background: var(--primary); color: white; border: none; padding: 1.1rem; width: 100%; border-radius: 14px; font-weight: 700; font-size: 1.05rem; cursor: pointer; position: relative; }
            .btn:disabled { background: #475569; cursor: not-allowed; }
            .spinner { display: none; width: 20px; height: 20px; border: 3px solid rgba(255,255,255,0.3); border-radius: 50%; border-top-color: #fff; animation: spin 1s linear infinite; margin: 0 auto; }
            @keyframes spin { to { transform: rotate(360deg); } }
        </style>
    </head>
    <body>
        <div class="card">
            <div class="badge">KTU 2024 VERIFIED</div>
            <h1>KTU Result Engine</h1>
            <p style="color: #94a3b8; font-size: 0.95rem; margin-bottom: 2rem;">College of Engineering Trikaripur</p>
            <form method="post" enctype="multipart/form-data" id="uploadForm">
                <input type="file" name="file" id="fileInput" accept=".pdf" multiple style="display:none" onchange="updateFileName(this)">
                <div class="upload-box" onclick="document.getElementById('fileInput').click()">
                    <div id="filename"><svg style="width:40px;height:40px;margin-bottom:10px;fill:var(--primary)" viewBox="0 0 24 24"><path d="M14,2L20,8V20A2,2 0 0,1 18,22H6A2,2 0 0,1 4,20V4A2,2 0 0,1 6,2H14M18,20V9H13V4H6V20H18M12,12L16,16H13.5V19H10.5V16H8L12,12Z" /></svg><br>Tap to Select PDFs</div>
                </div>
                <button type="submit" class="btn" id="submitBtn">
                    <span id="btnText">GENERATE REPORT</span>
                    <div class="spinner" id="btnSpinner"></div>
                </button>
            </form>
        </div>
        <script>
            function updateFileName(input) {
                const display = document.getElementById('filename');
                if (input.files.length > 0) { display.innerHTML = `<span style="color:var(--success)">✓</span> ${input.files.length} File(s) Selected`; }
            }

            const form = document.getElementById('uploadForm');
            const btn = document.getElementById('submitBtn');
            const text = document.getElementById('btnText');
            const spinner = document.getElementById('btnSpinner');

            form.onsubmit = function() {
                text.style.display = 'none';
                spinner.style.display = 'block';
                btn.disabled = true;
                
                // Spinner Reset: Listens for focus (download pop-up) or 5s timeout
                window.addEventListener('focus', function reset() {
                    text.style.display = 'block'; spinner.style.display = 'none';
                    btn.disabled = false; window.removeEventListener('focus', reset);
                }, { once: true });

                setTimeout(() => {
                    text.style.display = 'block'; spinner.style.display = 'none'; btn.disabled = false;
                }, 5000);
            };
        </script>
    </body>
    </html>
    ''')

if __name__ == '__main__':
    app.run(debug=True)

