from flask import Flask, render_template_string, request, send_file
import pandas as pd
import PyPDF2
import re
import io

app = Flask(__name__)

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
            
            
            reg_pattern = r"\b[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b|\bL[A-Z]{3}\d{2}[A-Z]{2}\d{3}\b"
            reg_nos = re.findall(reg_pattern, content)
            
            students = []
            for reg in reg_nos:
                row = {"Register No": reg}
                start_p = content.find(reg)
                chunk = content[start_p:start_p+600] 
                grades = re.findall(r"([A-Z]{2,3}\d{3})\s*\(([^)]+)\)", chunk)
                for c, g in grades:
                    if c in courses: row[c] = g.strip()
                students.append(row)

            df = pd.DataFrame(students)
            if df.empty: continue 
            
            for c in courses: 
                if c not in df.columns: df[c] = ""
            df = df[["Register No"] + courses]

            p_grades, f_grades = {'S','A+','A','B+','B','C+','C','D','P'}, {'F','FE','I'}
            metrics = ["Pass Percentage", "Pass Count", "Fail Count", "No of S grades", "No of A+ grades", "No of A grades", "No of B+ grades", "No of B grades", "No of C+ grades", "No of C grades", "No of D grades", "No of P grades", "No of F grades", "No of FE grades", "No of I grades"]
            
            analysis_rows = []
            for metric in metrics:
                res_row = [metric]
                for col in courses:
                    col_data = df[col].astype(str).tolist()
                    p = sum(1 for v in col_data if v in p_grades)
                    f = sum(1 for v in col_data if v in f_grades)
                    if metric == "Pass Percentage":
                        res_row.append(f"{(p/(p+f)*100):.2f}%" if (p+f)>0 else "0%")
                    elif metric == "Pass Count": res_row.append(p)
                    elif metric == "Fail Count": res_row.append(f)
                    else:
                        target = metric.split(" ")[2]
                        res_row.append(col_data.count(target))
                analysis_rows.append(res_row)

            sheet_name = dept_name[:31]
            workbook  = writer.book
            worksheet = workbook.add_worksheet(sheet_name)
            
            fmt_border = workbook.add_format({'border': 1, 'align': 'center'})
            fmt_fail = workbook.add_format({'border': 1, 'font_color': 'red', 'bold': True, 'align': 'center'})
            fmt_header = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#34495e', 'font_color': 'white', 'align': 'center'})
            fmt_dept_title = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#2980b9', 'font_color': 'white', 'align': 'center', 'font_size': 14})
            fmt_merge_analysis = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#27ae60', 'font_color': 'white', 'align': 'center'})

            num_cols = len(df.columns)
            worksheet.merge_range(0, 0, 0, num_cols - 1, dept_name, fmt_dept_title)

            for col_num, value in enumerate(df.columns):
                worksheet.write(1, col_num, value, fmt_header)

            row_idx = 2
            for row in df.values:
                for col_idx, val in enumerate(row):
                    v = str(val) if val and val != 'nan' else ""
                    style = fmt_fail if v == "F" else fmt_border
                    worksheet.write(row_idx, col_idx, v, style)
                row_idx += 1

            worksheet.merge_range(row_idx, 0, row_idx, num_cols - 1, "PERFORMANCE ANALYSIS OF ALL STUDENTS", fmt_merge_analysis)
            row_idx += 1

            for row in analysis_rows:
                for col_idx, val in enumerate(row):
                    worksheet.write(row_idx, col_idx, str(val), fmt_border)
                row_idx += 1

            worksheet.set_column(0, 0, 22)
            worksheet.set_column(1, num_cols, 12)

    output.seek(0)
    return output

@app.route('/', methods=['GET', 'POST'])
def home():
    if request.method == 'POST':
        file = request.files['file']
        return send_file(convert_pdf_to_excel(file), as_attachment=True, download_name="KTU_Result_Clean.xlsx")
    
    return render_template_string('''
    <!DOCTYPE html>
    <html>
    <head>
        <title>KTU Result Pro</title>
        <style>
            body { font-family: 'Inter', sans-serif; background: #0b0e14; color: #fff; display: flex; justify-content: center; align-items: center; height: 100vh; margin: 0; }
            .card { background: rgba(255, 255, 255, 0.03); border: 1px solid rgba(255, 255, 255, 0.1); backdrop-filter: blur(20px); padding: 50px; border-radius: 30px; text-align: center; width: 400px; box-shadow: 0 20px 40px rgba(0,0,0,0.4); }
            h1 { background: linear-gradient(45deg, #3498db, #2ecc71); -webkit-background-clip: text; -webkit-text-fill-color: transparent; }
            .upload-box { border: 2px dashed #3498db; border-radius: 15px; padding: 30px; margin: 25px 0; cursor: pointer; position: relative; }
            input[type="file"] { position: absolute; opacity: 0; width: 100%; height: 100%; top: 0; left: 0; cursor: pointer; }
            .btn { background: #3498db; color: white; border: none; padding: 15px; width: 100%; border-radius: 12px; font-weight: 600; cursor: pointer; transition: 0.3s; }
            .btn:hover { background: #2980b9; transform: scale(1.02); }
        </style>
    </head>
    <body>
        <div class="card">
            <h1>KTU Result Engine</h1>
            <p style="color: #888;">presented By Collage Union CETKR</p>
            <form method="post" enctype="multipart/form-data">
                <div class="upload-box">
                    <div id="filename">Select Result PDF</div>
                    <input type="file" name="file" accept=".pdf" required onchange="document.getElementById('filename').innerText = this.files[0].name">
                </div>
                <button type="submit" class="btn">GENERATE CLEAN REPORT</button>
            </form>
        </div>
    </body>
    </html>
    ''')

if __name__ == '__main__':
    app.run(debug=True)