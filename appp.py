from flask import Flask, render_template_string, request, send_file
import pandas as pd
import PyPDF2
import re
import io
from collections import Counter
from datetime import datetime

app = Flask(__name__)

# --- CONFIGURATION / BRANDING ---
COLLEGE_NAME = "APJ Abdul Kalam Technological University"
# Add your subject codes and names here to map them automatically
COURSE_MAP = {
    "CST302": "Compiler Design",
    "CST304": "Computer Graphics",
    "CST306": "Algorithm Analysis",
    "MCN301": "Disaster Management"
}

GRADE_POINTS = {'S': 10, 'A+': 9, 'A': 8, 'B+': 7, 'B': 6, 'C+': 5, 'C': 4, 'D': 3, 'P': 2, 'F': 0, 'FE': 0, 'I': 0}

def calculate_stats(df_input, courses, p_grades, f_grades):
    stats = []
    metrics = ["Pass Percentage", "Pass Count", "Fail Count", "No of S grades", "No of A+ grades", "No of A grades", "No of B+ grades", "No of B grades", "No of C+ grades", "No of C grades", "No of D grades", "No of P grades", "No of F grades"]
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
                target = metric.split(" ")[2]
                res_row.append(col_data.count(target))
        stats.append(res_row)
    return stats

def convert_pdf_to_excel(file_stream):
    text = ""
    reader = PyPDF2.PdfReader(file_stream)
    for page in reader.pages:
        text += page.extract_text() + "\n"

    dept_pattern = r"([A-Z &]+)\[Full Time\]"
    batches = list(re.finditer(dept_pattern, text))
    output = io.BytesIO()
    
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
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
            reg_year_val = Counter(years).most_common(1)[0][0]
            lat_year_val = str(int(reg_year_val) + 1)

            students = []
            p_list, f_list = {'S','A+','A','B+','B','C+','C','D','P'}, {'F','FE','I'}

            for m in all_regs:
                reg_no = f"{m[0]}{m[1]}{m[2]}{m[3]}" if m[0] else f"{m[4]}{m[5]}{m[6]}{m[7]}{m[8]}"
                s_year = m[1] if m[1] else m[6]
                is_lat = True if m[4] else False
                is_regular = (not is_lat and s_year == reg_year_val) or (is_lat and s_year == lat_year_val)
                
                row = {"Register No": reg_no, "Is_Regular": is_regular, "Total_Points": 0, "Arrears": 0}
                start_p = content.find(reg_no)
                chunk = content[start_p:start_p+600] 
                grades = re.findall(r"([A-Z]{2,3}\d{3})\s*\(([^)]+)\)", chunk)
                
                for c, g in grades:
                    if c in courses:
                        gv = g.strip()
                        row[c] = gv
                        row["Total_Points"] += GRADE_POINTS.get(gv, 0)
                        if gv in f_list: row["Arrears"] += 1
                students.append(row)

            df = pd.DataFrame(students)
            for c in courses: 
                if c not in df.columns: df[c] = ""

            df_regular = df[df["Is_Regular"] == True]
            toppers = df_regular.sort_values(by=["Total_Points", "Register No"], ascending=[False, True]).head(3)
            
            sheet_name = dept_name[:31]
            workbook, worksheet = writer.book, writer.book.add_worksheet(sheet_name)
            
            # --- STYLES ---
            f_border = workbook.add_format({'border': 1, 'align': 'center'})
            f_fail = workbook.add_format({'border': 1, 'font_color': 'red', 'bold': True, 'align': 'center'})
            f_head = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#34495e', 'font_color': 'white', 'align': 'center'})
            f_title = workbook.add_format({'bold': True, 'bg_color': '#2980b9', 'font_color': 'white', 'align': 'center', 'font_size': 16})
            f_sec = lambda c: workbook.add_format({'bold': True, 'border': 1, 'bg_color': c, 'font_color': 'white', 'align': 'center'})

            worksheet.set_column(0, 0, 40)
            worksheet.set_column(1, 20, 12)

            # --- BRANDING HEADER ---
            worksheet.merge_range(0, 0, 0, len(courses), COLLEGE_NAME, f_title)
            worksheet.merge_range(1, 0, 1, len(courses), f"Academic Result Analysis - {dept_name} (Batch 20{reg_year_val})", f_border)
            
            # 1: RAW DATA
            row_idx = 3
            for col_num, value in enumerate(["Register No"] + courses): worksheet.write(row_idx, col_num, value, f_head)
            row_idx += 1
            for _, row in df.iterrows():
                for col_idx, col_name in enumerate(["Register No"] + courses):
                    val = str(row[col_name]) if pd.notna(row[col_name]) else ""
                    style = f_fail if val == "F" else f_border
                    worksheet.write(row_idx, col_idx, val, style)
                row_idx += 1

            # 2 & 3: ANALYSES
            for t, d, c in [("ALL STUDENTS PERFORMANCE", df, '#e67e22'), (f"REGULAR STUDENTS PERFORMANCE (20{reg_year_val})", df_regular, '#27ae60')]:
                row_idx += 1
                worksheet.merge_range(row_idx, 0, row_idx, len(courses), t, f_sec(c))
                row_idx += 1
                stats = calculate_stats(d, courses, p_list, f_list)
                for r in stats:
                    for ci, v in enumerate(r): worksheet.write(row_idx, ci, str(v), f_border)
                    row_idx += 1

            # 4: TOPPERS
            row_idx += 1
            worksheet.merge_range(row_idx, 0, row_idx, 2, "TOP 3 TOPPERS (REGULAR)", f_sec('#8e44ad'))
            row_idx += 1
            for r, (_, tr) in enumerate(toppers.iterrows(), 1):
                worksheet.write(row_idx, 0, f"Rank {r}", f_border); worksheet.write(row_idx, 1, tr["Register No"], f_border); worksheet.write(row_idx, 2, tr["Total_Points"], f_border)
                row_idx += 1

            # 5: SUBJECT MAPPING & HORIZONTAL
            row_idx += 1
            worksheet.merge_range(row_idx, 0, row_idx, 13, "SUBJECT WISE ANALYSIS WITH COURSE NAMES", f_sec('#d35400'))
            row_idx += 1
            h = ["Code", "Course Name", "Pass %", "S", "A+", "A", "B+", "B", "C+", "C", "D", "P", "F"]
            for ci, hv in enumerate(h): worksheet.write(row_idx, ci, hv, f_head)
            for col in courses:
                row_idx += 1
                cd = df_regular[col].astype(str).tolist()
                p = sum(1 for v in cd if v in p_list)
                t = p + sum(1 for v in cd if v in f_list)
                worksheet.write(row_idx, 0, col, f_border)
                worksheet.write(row_idx, 1, COURSE_MAP.get(col, "N/A"), f_border)
                worksheet.write(row_idx, 2, f"{(p/t*100):.2f}%" if t>0 else "0%", f_border)
                for i, g in enumerate(['S','A+','A','B+','B','C+','C','D','P','F'], 3):
                    worksheet.write(row_idx, i, cd.count(g), f_border)

            # 6: REMEDIAL LIST (Action Plan)
            row_idx += 2
            worksheet.merge_range(row_idx, 0, row_idx, 1, "REMEDIAL / AT-RISK STUDENTS", f_sec('#c0392b'))
            critical = df_regular[df_regular["Arrears"] >= 3]["Register No"].tolist()
            support = df_regular[(df_regular["Arrears"] > 0) & (df_regular["Arrears"] < 3)]["Register No"].tolist()
            row_idx += 1
            worksheet.write(row_idx, 0, "Critical (3+ Failures)", f_head); worksheet.write(row_idx, 1, ", ".join(critical) if critical else "None", f_border)
            row_idx += 1
            worksheet.write(row_idx, 0, "Needs Support (1-2 Failures)", f_head); worksheet.write(row_idx, 1, ", ".join(support) if support else "None", f_border)

            
    output.seek(0)
    return output

@app.route('/', methods=['GET', 'POST'])
def home():
    if request.method == 'POST':
        file = request.files['file']
        return send_file(convert_pdf_to_excel(file), as_attachment=True, download_name="Official_Result_Analysis.xlsx")
    return render_template_string('''
    <!DOCTYPE html>
    <html>
    <head>
        <title>KTU Result Engine Pro</title>
        <style>
            body { font-family: 'Inter', sans-serif; background: #0f172a; color: #fff; display: flex; justify-content: center; align-items: center; height: 100vh; margin: 0; }
            .card { background: rgba(255, 255, 255, 0.05); border: 1px solid rgba(255, 255, 255, 0.1); padding: 50px; border-radius: 30px; text-align: center; width: 450px; box-shadow: 0 25px 50px rgba(0,0,0,0.5); }
            h1 { background: linear-gradient(45deg, #3498db, #1abc9c); -webkit-background-clip: text; -webkit-text-fill-color: transparent; font-size: 2rem; }
            .upload-box { border: 2px dashed #3498db; border-radius: 15px; padding: 30px; margin: 25px 0; cursor: pointer; transition: 0.3s; }
            .upload-box:hover { background: rgba(52, 152, 219, 0.1); }
            .btn { background: #3498db; color: white; border: none; padding: 15px; width: 100%; border-radius: 12px; font-weight: bold; cursor: pointer; }
            #filename { color: #3498db; margin-bottom: 10px; font-weight: 500; }
        </style>
    </head>
    <body>
        <div class="card">
            <h1>KTU Result Engine</h1>
            <p style="color: #94a3b8;">From College Of Engineering Trikaripur</p>
            <form method="post" enctype="multipart/form-data">
                <div class="upload-box" onclick="document.getElementById('fileInput').click()">
                    <div id="filename">Select Result PDF</div>
                    <input type="file" name="file" id="fileInput" accept=".pdf" style="display:none" onchange="document.getElementById('filename').innerText = this.files[0].name">
                </div>
                <button type="submit" class="btn">GENERATE REPORT</button>
            </form>
        </div>
    </body>
    </html>
    ''')

if __name__ == '__main__':
    app.run(debug=True)
