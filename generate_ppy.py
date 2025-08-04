import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.dml.color import RGBColor
import nltk
nltk.download('punkt', quiet=True)
nltk.download('punkt_tab', quiet=True)
from sumy.parsers.plaintext import PlaintextParser
from sumy.nlp.tokenizers import Tokenizer
from sumy.summarizers.lex_rank import LexRankSummarizer

def summarize_text(text, sentences=3):
    parser = PlaintextParser.from_string(text, Tokenizer("english"))
    summarizer = LexRankSummarizer()
    summary = summarizer(parser.document, sentences_count=sentences)
    return "\n• " + "\n• ".join(str(sentence) for sentence in summary)

def get_column_by_keywords(df, keywords, used=[]):
    for col in df.columns:
        col_lower = col.lower().strip()
        if col in used:
            continue
        matches = sum(k in col_lower for k in keywords)
        if matches >= 1:
            used.append(col)
            return col
    return None

def detect_excel_format_flexible(df):
    columns = [col.lower().strip() for col in df.columns]
    if "metric" in columns and any("fy" in col for col in columns):
        return "steel_comparison"
    if any("slide" in col or "title" in col for col in columns) and any("point" in col for col in columns):
        return "structured"
    if "notes" in columns and "section" in columns:
        return "paragraph"
    if all(k in columns for k in ["task", "assigned", "status", "deadline"]):
        return "task_table"
    if "feature" in columns and any("option" in col for col in columns):
        return "comparison_table"
    if all(k in columns for k in ["region", "product", "quarter", "units", "revenue", "expenses", "profit"]):
        return "finance_sales"
    return "unknown"

# Load Excel
file_name = "uploaded_data.xlsx"
xls = pd.ExcelFile(file_name)
sheet_names = xls.sheet_names

# Smartly decide mode
if len(sheet_names) == 2:
    df1 = pd.read_excel(xls, sheet_names[0])
    df2 = pd.read_excel(xls, sheet_names[1])

    df1.columns = df1.columns.str.strip().str.lower()
    df2.columns = df2.columns.str.strip().str.lower()

    df1.set_index(df1.columns[0], inplace=True)
    df2.set_index(df2.columns[0], inplace=True)

    df1 = df1.T
    df2 = df2.T

    company1_name = sheet_names[0].strip()
    company2_name = sheet_names[1].strip()

    df1.columns = df1.columns.str.strip().str.lower()
    df2.columns = df2.columns.str.strip().str.lower()

    # Dynamically detect common metrics
    key_metrics = [col for col in df1.columns if col in df2.columns]
    if not key_metrics:
        raise ValueError("❌ No matching metrics found between the two sheets.")



    company1_df = df1
    company2_df = df2
    fmt = "steel_comparison"
    df = None

else:
    df = pd.read_excel(xls, sheet_names[0])
    df.columns = df.columns.str.strip()
    fmt = detect_excel_format_flexible(df)
    print("Excel Columns:", df.columns.tolist())
    print(f"\n📘 Detected Excel format: {fmt}")
    print(df.head())


# Create presentation
ppt = Presentation()
title_slide = ppt.slides.add_slide(ppt.slide_layouts[0])
title_slide.shapes.title.text = "Generated Presentation"
title_slide.placeholders[1].text = "Auto-created from Excel using AI Tool"

used_columns = []

if fmt == "structured":
    title_col  = get_column_by_keywords(df, ["slide", "title", "heading"], used_columns)
    point1_col = get_column_by_keywords(df, ["point", "1", "bullet"], used_columns)
    point2_col = get_column_by_keywords(df, ["point", "2", "bullet"], used_columns)
    point3_col = get_column_by_keywords(df, ["point", "3", "bullet"], used_columns)
    for _, row in df.iterrows():
        slide = ppt.slides.add_slide(ppt.slide_layouts[1])
        slide.shapes.title.text = str(row[title_col])
        tf = slide.placeholders[1].text_frame
        tf.text = str(row[point1_col])
        if point2_col and pd.notna(row.get(point2_col)):
            tf.add_paragraph().text = str(row[point2_col])
        if point3_col and pd.notna(row.get(point3_col)):
            tf.add_paragraph().text = str(row[point3_col])

elif fmt == "paragraph":
    section_col = get_column_by_keywords(df, ["section"], used_columns)
    notes_col   = get_column_by_keywords(df, ["notes"], used_columns)
    for _, row in df.iterrows():
        slide = ppt.slides.add_slide(ppt.slide_layouts[1])
        slide.shapes.title.text = str(row[section_col])
        summary = summarize_text(str(row[notes_col]), sentences=3)
        slide.placeholders[1].text_frame.text = summary

elif fmt == "task_table":
    task_col     = get_column_by_keywords(df, ["task"], used_columns)
    assigned_col = get_column_by_keywords(df, ["assigned"], used_columns)
    status_col   = get_column_by_keywords(df, ["status"], used_columns)
    deadline_col = get_column_by_keywords(df, ["deadline"], used_columns)
    slide = ppt.slides.add_slide(ppt.slide_layouts[1])
    slide.shapes.title.text = "Project Task Summary"
    tf = slide.placeholders[1].text_frame
    for _, row in df.iterrows():
        line = f"🔹 {row[task_col]} — {row[assigned_col]} — {row[status_col]} (Due: {row[deadline_col]})"
        tf.add_paragraph().text = line

elif fmt == "comparison_table":
    title_col = get_column_by_keywords(df, ["feature"], used_columns)
    options = [col for col in df.columns if "option" in col.lower()]
    slide = ppt.slides.add_slide(ppt.slide_layouts[1])
    slide.shapes.title.text = "Feature Comparison Table"
    tf = slide.placeholders[1].text_frame
    for _, row in df.iterrows():
        line = f"🔹 {row[title_col]}: " + " | ".join(f"{opt}: {row[opt]}" for opt in options)
        tf.add_paragraph().text = line

elif fmt == "finance_sales":
    region_col   = get_column_by_keywords(df, ["region"], used_columns)
    product_col  = get_column_by_keywords(df, ["product"], used_columns)
    quarter_col  = get_column_by_keywords(df, ["quarter"], used_columns)
    units_col    = get_column_by_keywords(df, ["units"], used_columns)
    revenue_col  = get_column_by_keywords(df, ["revenue"], used_columns)
    expense_col  = get_column_by_keywords(df, ["expense"], used_columns)
    profit_col   = get_column_by_keywords(df, ["profit"], used_columns)
    for _, row in df.iterrows():
        slide = ppt.slides.add_slide(ppt.slide_layouts[1])
        slide.shapes.title.text = f"{row[region_col]} - {row[product_col]}"
        tf = slide.placeholders[1].text_frame
        tf.text = f"Quarter: {row[quarter_col]}"
        tf.add_paragraph().text = f"Units: {row[units_col]}"
        tf.add_paragraph().text = f"Revenue: ₹{row[revenue_col]}"
        tf.add_paragraph().text = f"Expenses: ₹{row[expense_col]}"
        tf.add_paragraph().text = f"Profit: ₹{row[profit_col]}"

elif fmt == "steel_comparison":
    slide = ppt.slides.add_slide(ppt.slide_layouts[5])
    slide.shapes.title.text = f"{company1_name} vs {company2_name} - Quarterly Metrics"
    tf = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(8.5), Inches(4.5)).text_frame
    summary = (
         f"📌 This slide provides a quarterly comparison between {company1_name} and {company2_name} across key metrics:\n"
        + "\n".join([f"- {metric.title()}" for metric in key_metrics]) +
        f"\n🔍 Data shown across {len(company1_df.index)} quarters."
)

    for line in summary.split('\n'):
        p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(18)

   # Revenue Chart
    """chart_data = CategoryChartData()
    chart_data.categories = company1_df.index
    revenue_col = next((col for col in company1_df.columns if "revenue" in col), None)
    if not revenue_col:
       raise ValueError("❌ 'Revenue per ton' column not found in {company1_name} data.")
    chart_data.add_series("Revenue per Ton", company1_df[revenue_col])

    slide = ppt.slides.add_slide(ppt.slide_layouts[5])
    slide.shapes.title.text = f"{revenue_col.title()} ({company1_name})"
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(8), Inches(4.5), chart_data)"""

    # 📊 Comparison charts for all key metrics
    # Get common metrics across both companies
    # 📊 Comparison charts for all key metrics
    for metric in key_metrics:
        tata_col = next((col for col in company1_df.columns if col == metric), None)
        jsw_col = next((col for col in company2_df.columns if col == metric), None)

        if tata_col and jsw_col:
            slide = ppt.slides.add_slide(ppt.slide_layouts[5])
            slide.shapes.title.text = f"{metric.title()} Comparison"

            chart_data = CategoryChartData()
            chart_data.categories = list(company1_df.index)
            chart_data.add_series(company1_name, list(company1_df[tata_col]))
            chart_data.add_series(company2_name, list(company2_df[jsw_col]))

            slide.shapes.add_chart(
                XL_CHART_TYPE.COLUMN_CLUSTERED,
                Inches(1), Inches(2), Inches(8), Inches(4.5),
                chart_data
            )
# 🧠 AI Summary Slide
    last_quarters = company1_df.index[-2:]
    summary_text = "📌 AI Summary - Last 2 Quarters Comparison:\n"

    for quarter in last_quarters:
        summary_text += f"\n📅 {quarter}:\n"
        for metric in key_metrics:
           val1 = company1_df.at[quarter, metric] if metric in company1_df.columns else None
           val2 = company2_df.at[quarter, metric] if metric in company2_df.columns else None
           if pd.notna(val1) and pd.notna(val2):
            better = f"{company1_name}" if val1 > val2 else f"{company2_name}"
            summary_text += f"• {metric.title()}: {better} performed better ({val1:.2f} vs {val2:.2f})\n"


    slide = ppt.slides.add_slide(ppt.slide_layouts[1])
    slide.shapes.title.text = "AI Summary Slide"
    tf = slide.placeholders[1].text_frame
    tf.clear()   #clear default paragraph
    for i, line in enumerate(summary_text.strip().split('\n')):
        p = tf.add_paragraph()
        p.text = line
        p.font.name = 'Calibri'
        p.font.size = Pt(18)
        p.level = 0
        if "📌" in line or "📅" in line:
            p.font.bold = True
            p.font.size = Pt(20)
    

    # 📊 Final Fixed Table Slide
    slide = ppt.slides.add_slide(ppt.slide_layouts[5])
    slide.shapes.title.text = f"{company1_name} vs {company2_name} - Quarterly Metrics"

    rows = len(company1_df.index) + 1
    cols = len(key_metrics) * 2 + 1  # 1 for Quarter + 2 per metric

    left = Inches(0.1)
    top = Inches(2.0)
    width = Inches(8.0)
    height = Inches(0.9 + 0.35 * rows)

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    # ⚙️ Column Widths
    table.columns[0].width = Inches(0.7)  # Quarter column narrower
    for col in range(1, cols):
        table.columns[col].width = Inches(0.9)

    # 🏷️ Header Row
    table.cell(0, 0).text = "Quarter"
    for i, metric in enumerate(key_metrics):
        table.cell(0, i*2 + 1).text = f"{metric.title()} (Tata)"
        table.cell(0, i*2 + 2).text = f"{metric.title()} (JSW)"

    # ✏️ Style Header Text
    for c in range(cols):
        cell = table.cell(0, c)
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(9) if c == 0 else Pt(10)  # smaller for "Quarter"
        p.font.bold = True
        p.alignment = 1  # Center

    # 🔢 Fill Data
    for r, quarter in enumerate(company1_df.index, start=1):
        table.cell(r, 0).text = quarter
        p = table.cell(r, 0).text_frame.paragraphs[0]
        p.font.size = Pt(9)
        p.alignment = 1  # Center

        for i, metric in enumerate(key_metrics):
            tata_val = company1_df.at[quarter, metric] if metric in company1_df.columns else None
            jsw_val = company2_df.at[quarter, metric] if metric in company2_df.columns else None

            tata_text = f"{tata_val:.2f}" if pd.notna(tata_val) else "-"
            jsw_text = f"{jsw_val:.2f}" if pd.notna(jsw_val) else "-"

            # Tata Cell
            cell_tata = table.cell(r, i*2 + 1)
            cell_tata.text = tata_text
            p = cell_tata.text_frame.paragraphs[0]
            p.font.size = Pt(10)  # 🔵 Do not reduce value size
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 112, 192)
            p.alignment = 1

            # JSW Cell
            cell_jsw = table.cell(r, i*2 + 2)
            cell_jsw.text = jsw_text
            p = cell_jsw.text_frame.paragraphs[0]
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = RGBColor(192, 0, 0)
            p.alignment = 1


# Done with steel comparison, no need to check other formats
    ppt.save("output_presentation.pptx")
    print("✅ Presentation generated: output_presentation.pptx")
    exit()

else:
    print("❌ Unsupported format – please map columns manually.")

ppt.save("output_presentation.pptx")
print("✅ Presentation generated: output_presentation.pptx")
