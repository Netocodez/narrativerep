from flask import Flask, render_template, request, send_file
import pandas as pd
import matplotlib
matplotlib.use('Agg')  # must come before importing pyplot
import matplotlib.pyplot as plt
from io import BytesIO
from docx import Document
from docx.shared import Inches
import os
import tempfile

app = Flask(__name__)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    if 'file' not in request.files:
        return "No file uploaded", 400

    file = request.files['file']
    if file.filename == '':
        return "No file selected", 400

    # Read Excel
    excel_file = pd.ExcelFile(file)
    df_2024 = excel_file.parse('2024 CA Assmt & Navigation')
    df_2025 = excel_file.parse('2025 CA Assmt & Navigation')

    # Clean columns
    df_2024.columns = df_2024.columns.astype(str).str.strip()
    df_2025.columns = df_2025.columns.astype(str).str.strip()

    # Numeric conversions
    df_2024['Adults_num'] = pd.to_numeric(df_2024['Adults'], errors='coerce').fillna(0)
    df_2024['Children_num'] = pd.to_numeric(df_2024['# Children'], errors='coerce').fillna(0)
    df_2025['Adults_num'] = pd.to_numeric(df_2025['Adults'], errors='coerce').fillna(0)
    df_2025['Children_num'] = pd.to_numeric(df_2025['# Children'], errors='coerce').fillna(0)

    # Totals
    adults_2024 = df_2024['Adults_num'].sum()
    children_2024 = df_2024['Children_num'].sum()
    adults_2025 = df_2025['Adults_num'].sum()
    children_2025 = df_2025['Children_num'].sum()

    # VS chart
    vs_2024 = df_2024['VS3'].astype(str).value_counts()
    vs_2025 = df_2025['VS'].astype(str).value_counts()
    vs_df = pd.DataFrame({'2024': vs_2024, '2025': vs_2025}).fillna(0)
    plt.figure(figsize=(6, 4))
    vs_df.plot(kind='bar', figsize=(6, 4))
    plt.title('VS Categories (2024 vs 2025)')
    plt.ylabel('Count')
    plt.tight_layout()
    vs_buf = BytesIO()
    plt.savefig(vs_buf, format='png')
    vs_buf.seek(0)
    plt.close()

    # Adults vs Children chart
    plt.figure(figsize=(6, 4))
    plt.bar(['Adults 2024', 'Children 2024', 'Adults 2025', 'Children 2025'],
            [adults_2024, children_2024, adults_2025, children_2025])
    plt.title('Adults and Children Served (2024 vs 2025)')
    plt.ylabel('Count')
    buf1 = BytesIO()
    plt.savefig(buf1, format='png')
    buf1.seek(0)
    plt.close()

    # DV chart
    dv_2024 = df_2024['DV'].astype(str).value_counts()
    dv_2025 = df_2025['DV'].astype(str).value_counts()
    dv_df = pd.DataFrame({'2024': dv_2024, '2025': dv_2025}).fillna(0)
    dv_df.plot(kind='bar', figsize=(6, 4))
    plt.title('DV Categories (2024 vs 2025)')
    plt.ylabel('Count')
    plt.tight_layout()
    buf2 = BytesIO()
    plt.savefig(buf2, format='png')
    buf2.seek(0)
    plt.close()

    # Build Word doc
    doc = Document()
    doc.add_heading('Housing Initiative Report (2024 & 2025)', 0)
    doc.add_heading('Introduction', level=1)
    doc.add_paragraph(
        "This report summarizes the 2024 and 2025 Housing Initiative datasets. "
        "It tracks adults and children served, including domestic violence (DV) categories "
        "and other relevant program indicators. Charts and key statistics below help decision "
        "makers identify trends and gaps between the two years."
    )
    doc.add_heading('Key Stats', level=1)
    doc.add_paragraph(
        f"In 2024, the initiative served {int(adults_2024):,} adults and "
        f"{int(children_2024):,} children. In 2025, the program served "
        f"{int(adults_2025):,} adults and {int(children_2025):,} children. "
        "This reflects overall program reach and can be used to assess year-to-year growth."
    )
    doc.add_heading('Adults vs Children Served', level=2)
    doc.add_picture(buf1, width=Inches(5))
    doc.add_paragraph(
        "This bar chart compares the total number of adults and children served "
        "in 2024 and 2025. It highlights the distribution of services between age groups "
        "and any significant year-to-year changes."
    )
    
    doc.add_heading('VS Categories', level=2)
    doc.add_picture(vs_buf, width=Inches(5))
    doc.add_paragraph(
        "This chart shows how different VS categories compare between 2024 and 2025. "
        "It provides insight into program focus or client needs by VS grouping."
    )
    
    doc.add_heading('DV Categories', level=2)
    doc.add_picture(buf2, width=Inches(5))
    doc.add_paragraph(
        "This chart shows how Domestic Violence (DV) categories are distributed "
        "across 2024 and 2025. It helps identify patterns in DV-related cases "
        "and potential shifts in client needs."
    )
    
    doc.add_heading('Conclusion', level=1)
    doc.add_paragraph(
        "The Housing Initiative data shows consistent service to both adults and children, "
        "with some variation in DV categories across years. "
        "Continued monitoring of DV categories is recommended to allocate resources effectively."
    )

    temp_dir = tempfile.mkdtemp()
    output_path = os.path.join(temp_dir, 'Housing_Initiative_Report.docx')
    doc.save(output_path)

    return send_file(output_path, as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)
