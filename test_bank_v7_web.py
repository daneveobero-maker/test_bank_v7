import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os
from datetime import datetime
import io
import openpyxl

# --- Constants and Configuration ---
st.set_page_config(layout="wide", page_title="Test Paper Generator")

LOTS_TAXONOMY = ['Remembering', 'Understanding', 'Applying', 'Remember', 'Understand', 'Apply']
HOTS_TAXONOMY = ['Analyzing', 'Evaluating', 'Creating', 'Analyze', 'Evaluate', 'Create', 'Synthesis', 'Analysis', 'Evaluation']
HEADER_MAPPING = {
    'subject_code': ['Subject Code', 'subject code', 'Subject_Code'], 'description': ['Description', 'description', 'Subject Description'],
    'exam_period': ['Exam Period', 'exam period', 'Exam_Period', 'Period'], 'learning_outcome': ['Learning Outcome', 'learning outcome', 'LO'],
    'topic': ['Topic', 'topic', 'Chapter', 'Unit'], 'question_text': ['QUESTION', 'Question', 'Question Text'],
    'question_type': ['Question Type', 'question type', 'Type of Question'], 'taxonomy': ['Taxonomy', 'taxonomy', 'Bloom Taxonomy', 'Cognitive Level'],
    'choice_a': ['Choice A', 'choice a', 'A', 'Option A', 'A)'], 'choice_b': ['Choice B', 'choice b', 'B', 'Option B', 'B)'],
    'choice_c': ['Choice C', 'choice c', 'C', 'Option C', 'C)'], 'choice_d': ['Choice D', 'choice d', 'D', 'Option D', 'D)'],
    'answer': ['Answer', 'answer', 'Correct Answer', 'Key']
}

# --- Helper Functions (Directly from original code, adapted for Streamlit) ---

def normalize_headers(df):
    """Normalizes DataFrame headers based on HEADER_MAPPING."""
    normalized_df = df.copy()
    column_mapping = {}
    standard_name_map = {
        'subject_code': 'Subject Code', 'description': 'Description', 'exam_period': 'Exam Period',
        'learning_outcome': 'Learning Outcome', 'topic': 'Topic', 'question_text': 'Question Text',
        'question_type': 'Question Type', 'taxonomy': 'Taxonomy', 'choice_a': 'Choice A',
        'choice_b': 'Choice B', 'choice_c': 'Choice C', 'choice_d': 'Choice D', 'answer': 'Answer'
    }
    current_columns = {str(col).strip(): col for col in df.columns}
    for standard_field, possible_headers in HEADER_MAPPING.items():
        for header in possible_headers:
            if header.strip() in current_columns:
                column_mapping[current_columns[header.strip()]] = standard_name_map[standard_field]
                break
    normalized_df.rename(columns=column_mapping, inplace=True)
    return normalized_df

@st.cache_data
def get_master_data(uploaded_files):
    """Loads, normalizes, and caches the master question data from uploaded files."""
    if not uploaded_files:
        return None
    all_data = []
    for file in uploaded_files:
        try:
            # Use the file object directly with pandas
            df = pd.read_excel(file)
            all_data.append(normalize_headers(df))
        except Exception as e:
            st.error(f"Error processing {file.name}: {e}")
            return None
    if not all_data:
        return None

    master_df = pd.concat(all_data, ignore_index=True)
    required_cols = ['Question Text', 'Taxonomy', 'Answer', 'Exam Period']
    missing_cols = [col for col in required_cols if col not in master_df.columns]
    if missing_cols:
        st.error(f"Required column(s) not found in the uploaded files: {', '.join(missing_cols)}")
        return None

    master_df.dropna(subset=required_cols, inplace=True)
    return master_df

def set_cell_border(cell, **kwargs):
    """Helper function to set cell borders in a docx table."""
    tc, tcPr = cell._tc, cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        if edge_data := kwargs.get(edge):
            tag = OxmlElement(f'w:{edge}')
            for key, val in edge_data.items():
                tag.set(qn(f'w:{key}'), str(val))
            tcBorders.append(tag)
    tcPr.append(tcBorders)

# --- Word Document Generation Logic (Adapted for in-memory operations) ---

def create_word_document(questions_df, settings, left_image, right_image):
    """Generates the Word document in-memory."""
    doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(10)
    p_fmt = style.paragraph_format
    p_fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p_fmt.space_before = Pt(0)
    p_fmt.space_after = Pt(0)

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(13)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    # --- Header ---
    header_table = doc.add_table(rows=1, cols=3)
    tbl_pr = header_table._tblPr
    tbl_layout = OxmlElement('w:tblLayout')
    tbl_layout.set(qn('w:type'), 'fixed')
    tbl_pr.append(tbl_layout)
    header_table.cell(0, 0).width = Inches(2.25)
    header_table.cell(0, 1).width = Inches(3.0)
    header_table.cell(0, 2).width = Inches(2.25)

    if left_image:
        p_left = header_table.cell(0, 0).paragraphs[0]
        p_left.add_run().add_picture(left_image, width=Inches(0.77))
        p_left.alignment = WD_ALIGN_PARAGRAPH.CENTER
        header_table.cell(0, 0).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    
    cell_center = header_table.cell(0, 1)
    header_lines = [
        "ST. JOHN PAUL II COLLEGE OF DAVAO", "COLLEGE OF BUSINESS ADMINISTRATION",
        settings['school_year'], settings['exam_term'].upper(), settings['subject_code'].upper()
    ]
    for i, line in enumerate(header_lines):
        p = cell_center.paragraphs[0] if i == 0 else cell_center.add_paragraph()
        p.clear()
        run = p.add_run(line)
        run.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

    if right_image:
        p_right = header_table.cell(0, 2).paragraphs[0]
        p_right.add_run().add_picture(right_image, width=Inches(0.83))
        p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
        header_table.cell(0, 2).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    no_border = {"val": "nil"}
    for cell in header_table._cells:
        set_cell_border(cell, top=no_border, bottom=no_border, left=no_border, right=no_border)
        
    instruction_text = "INSTRUCTIONS: Shade the letter of the correct answer on the ZipGrade answer sheet. Make sure to fill in the bubbles completely and avoid stray marks."
    p_instruction = doc.add_paragraph(instruction_text)
    p_instruction.paragraph_format.space_after = Pt(4)

    # --- Questions ---
    if settings['output_format'] == "Two-Column Format":
        new_section = doc.add_section(WD_SECTION_START.CONTINUOUS)
        # Copy page settings (simplified for Streamlit)
        new_section.page_width, new_section.page_height = section.page_width, section.page_height
        new_section.top_margin, new_section.bottom_margin = section.top_margin, section.bottom_margin
        new_section.left_margin, new_section.right_margin = section.left_margin, section.right_margin
        sectPr = new_section._sectPr
        cols = OxmlElement('w:cols')
        cols.set(qn('w:num'), '2')
        cols.set(qn('w:space'), '432') # Corresponds to 0.3" space
        sectPr.append(cols)
        generate_questions_standard(doc, questions_df)
    elif settings['output_format'] == "Standard Choices":
        generate_questions_standard(doc, questions_df)
    else: # Horizontal Choices
        generate_questions_horizontal(doc, questions_df)

    # Save to a byte stream
    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    return doc_io

def generate_questions_horizontal(doc, questions_df):
    questions_table = doc.add_table(rows=0, cols=4)
    questions_table.width = Inches(7.5)
    border_props = {"sz": "4", "val": "single", "color": "#000000"}
    for idx, (_, row) in enumerate(questions_df.iterrows(), 1):
        merged_cell = questions_table.add_row().cells[0].merge(questions_table.rows[-1].cells[3])
        p = merged_cell.paragraphs[0]; p.clear(); run = p.add_run(f"{idx}. {str(row.get('Question Text', ''))}"); run.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.space_before = Pt(2)
        
        choices_row_cells = questions_table.add_row().cells
        choices_text = [f"A) {str(row.get('Choice A', ''))}", f"B) {str(row.get('Choice B', ''))}", f"C) {str(row.get('Choice C', ''))}", f"D) {str(row.get('Choice D', ''))}"]
        for i, cell in enumerate(choices_row_cells):
            p = cell.paragraphs[0]; p.clear(); run = p.add_run(choices_text[i]); run.italic = True
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.space_after = Pt(2)
            set_cell_border(cell, bottom=border_props)

def generate_questions_standard(doc, questions_df):
    for idx, (_, row) in enumerate(questions_df.iterrows(), 1):
        p_question = doc.add_paragraph(); p_question.paragraph_format.space_before = Pt(8)
        run = p_question.add_run(f"{idx}. {str(row.get('Question Text', ''))}"); run.bold = True
        
        choices_text = [f"A) {str(row.get('Choice A', ''))}", f"B) {str(row.get('Choice B', ''))}", f"C) {str(row.get('Choice C', ''))}", f"D) {str(row.get('Choice D', ''))}"]
        for choice in choices_text:
            p_choice = doc.add_paragraph(); p_choice.paragraph_format.left_indent = Inches(0.25); p_choice.paragraph_format.space_after = Pt(2)
            run = p_choice.add_run(choice); run.italic = True

def generate_zipgrade_key(questions_df):
    """Generates the ZipGrade Excel answer key in-memory."""
    template_path = "Zipgrade Template.xlsx"
    if not os.path.exists(template_path):
        st.warning("Could not find 'Zipgrade Template.xlsx'. The answer key file will not be generated.")
        return None
    
    try:
        workbook = openpyxl.load_workbook(template_path)
        sheet = workbook.active
        start_row = 3
        for index, row_data in questions_df.iterrows():
            cell_to_write = f"B{start_row + index}"
            sheet[cell_to_write] = row_data['Answer']

        excel_io = io.BytesIO()
        workbook.save(excel_io)
        excel_io.seek(0)
        return excel_io
    except Exception as e:
        st.error(f"An error occurred while creating the Zipgrade answer key: {e}")
        return None

# --- Streamlit UI ---

st.title("🎓 Test Paper Generator v7")
st.markdown("This application generates a formatted test paper and a ZipGrade-compatible answer key from Excel question banks.")

# --- Session State Initialization ---
if 'master_data' not in st.session_state:
    st.session_state.master_data = None
if 'generated_files' not in st.session_state:
    st.session_state.generated_files = None


# --- Sidebar for Controls ---
with st.sidebar:
    st.header("⚙️ Controls & Settings")

    # 1. File Selection
    st.subheader("1. Upload Question Banks")
    uploaded_files = st.file_uploader(
        "Select Excel files (.xlsx, .xls)",
        type=['xlsx', 'xls'],
        accept_multiple_files=True
    )
    
    master_df = None
    if uploaded_files:
        with st.spinner("Processing files..."):
            master_df = get_master_data(uploaded_files)
        if master_df is not None:
            st.success(f"{len(uploaded_files)} files loaded successfully!")
            st.session_state.master_data = master_df
    
    # 2. Exam Period Distribution
    st.subheader("2. Exam Period Distribution")
    if st.session_state.master_data is not None:
        if 'Exam Period' in st.session_state.master_data.columns:
            all_periods = st.session_state.master_data['Exam Period'].value_counts()
            
            period_percentages = {}
            total_pct = 0
            
            # Auto-distribute percentages initially
            num_periods = len(all_periods)
            initial_pct = 100 // num_periods if num_periods > 0 else 0
            remainder = 100 % num_periods if num_periods > 0 else 0
            
            st.markdown("**Set the percentage of questions from each period:**")
            for i, (period, count) in enumerate(all_periods.items()):
                pct = initial_pct + (1 if i < remainder else 0)
                period_percentages[period] = st.number_input(
                    f"{period} ({count} Qs)", min_value=0, max_value=100, value=pct, key=f"period_{period}"
                )
                total_pct += period_percentages[period]
            
            if total_pct == 100:
                st.metric(label="Total Percentage", value=f"{total_pct}%", delta="✓ Correct")
            else:
                st.metric(label="Total Percentage", value=f"{total_pct}%", delta=f"{100 - total_pct}% remaining", delta_color="inverse")
        else:
            st.warning("⚠️ 'Exam Period' column not found in the uploaded file(s).")
    else:
        st.info("Upload files to see exam period options.")

    # 3. Test Paper Settings
    st.subheader("3. Test Paper Settings")
    school_year = st.text_input("School Year", "S.Y. 2025-2026")
    exam_term = st.text_input("Examination Term", "FINAL EXAMINATION")
    subject_code = st.text_input("Subject Code", "BACC104A")

    left_image = st.file_uploader("Left Header Image", type=['png', 'jpg', 'jpeg'])
    right_image = st.file_uploader("Right Header Image", type=['png', 'jpg', 'jpeg'])

    output_format = st.selectbox(
        "Question Output Format",
        ["Horizontal Choices", "Standard Choices", "Two-Column Format"]
    )

    total_questions = st.number_input("Total Number of Questions", min_value=1, value=100)
    
    lots_percentage = st.slider("LOTS/HOTS Distribution (%) - (Drag to adjust)", 0, 100, 60)
    lots_count = round(total_questions * (lots_percentage / 100))
    hots_count = total_questions - lots_count

    col1, col2 = st.columns(2)
    with col1:
        st.metric("LOTS Questions", f"{lots_count} ({lots_percentage}%)")
    with col2:
        st.metric("HOTS Questions", f"{hots_count} ({100-lots_percentage}%)")

# --- Main Area for Actions and Results ---
main_col1, main_col2 = st.columns([1, 2])

with main_col1:
    st.subheader("✅ Actions")
    
    # Generate Master List Button
    if st.session_state.master_data is not None:
        summary_df = pd.DataFrame({
            'Category': ['LOTS Questions', 'HOTS Questions', 'Total Available'],
            'Count': [
                st.session_state.master_data[st.session_state.master_data['Taxonomy'].isin(LOTS_TAXONOMY)].shape[0],
                st.session_state.master_data[st.session_state.master_data['Taxonomy'].isin(HOTS_TAXONOMY)].shape[0],
                len(st.session_state.master_data)
            ]
        })

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            st.session_state.master_data.to_excel(writer, sheet_name='MasterList', index=False)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        st.download_button(
            label="📊 Download Master List",
            data=output.getvalue(),
            file_name=f"master_list_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    # Generate Test Paper Button
    if st.button("📝 Generate Test Paper & Answer Key", type="primary", use_container_width=True):
        st.session_state.generated_files = None # Clear previous results
        # --- Validation ---
        if st.session_state.master_data is None:
            st.error("Please upload question bank files first.")
        elif total_pct != 100:
            st.error("Exam period percentages must total 100%.")
        else:
            with st.spinner("Generating documents... This may take a moment."):
                error_messages = []
                all_required_questions = []

                for period, percentage in period_percentages.items():
                    if percentage == 0: continue
                    
                    num_questions_for_period = round(total_questions * (percentage / 100.0))
                    if num_questions_for_period == 0: continue

                    lots_needed = round(num_questions_for_period * (lots_percentage / 100.0))
                    hots_needed = num_questions_for_period - lots_needed

                    period_df = st.session_state.master_data[st.session_state.master_data['Exam Period'] == period]
                    period_lots = period_df[period_df['Taxonomy'].isin(LOTS_TAXONOMY)]
                    period_hots = period_df[period_df['Taxonomy'].isin(HOTS_TAXONOMY)]

                    if len(period_lots) < lots_needed:
                        error_messages.append(f"-> **{period}**: Not enough LOTS questions. (Required: {lots_needed}, Available: {len(period_lots)})")
                    if len(period_hots) < hots_needed:
                        error_messages.append(f"-> **{period}**: Not enough HOTS questions. (Required: {hots_needed}, Available: {len(period_hots)})")
                    
                    all_required_questions.append({
                        'period': period, 'lots': lots_needed, 'hots': hots_needed,
                        'df_lots': period_lots, 'df_hots': period_hots
                    })

                if error_messages:
                    st.error("Generation failed. Not enough questions in the selected files to meet your criteria:")
                    for msg in error_messages:
                        st.markdown(msg)
                else:
                    # --- If validation passes, proceed to select and generate ---
                    all_selected_questions = []
                    for req in all_required_questions:
                        if req['lots'] > 0:
                            all_selected_questions.append(req['df_lots'].sample(n=req['lots']))
                        if req['hots'] > 0:
                            all_selected_questions.append(req['df_hots'].sample(n=req['hots']))

                    if not all_selected_questions:
                        st.warning("No questions could be selected based on the criteria.")
                    else:
                        test_questions = pd.concat(all_selected_questions).sample(frac=1).reset_index(drop=True)
                        
                        settings = {
                            'school_year': school_year,
                            'exam_term': exam_term,
                            'subject_code': subject_code,
                            'output_format': output_format
                        }
                        
                        word_file = create_word_document(test_questions, settings, left_image, right_image)
                        excel_file = generate_zipgrade_key(test_questions)

                        st.session_state.generated_files = {
                            'word': word_file,
                            'excel': excel_file,
                            'questions_df': test_questions
                        }
                        st.success("✅ Documents generated successfully! See download links. ➡️")


with main_col2:
    st.subheader("📄 Generated Files")
    if st.session_state.generated_files:
        st.info(f"A test with **{len(st.session_state.generated_files['questions_df'])}** questions has been prepared.")
        
        dl_col1, dl_col2 = st.columns(2)
        with dl_col1:
            st.download_button(
                label="📥 Download Test Paper (.docx)",
                data=st.session_state.generated_files['word'],
                file_name=f"test_paper_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        
        with dl_col2:
            if st.session_state.generated_files['excel']:
                st.download_button(
                    label="📥 Download Answer Key (.xlsx)",
                    data=st.session_state.generated_files['excel'],
                    file_name=f"answer_key_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        
        with st.expander("Preview Selected Questions"):
            st.dataframe(st.session_state.generated_files['questions_df'][['Question Text', 'Answer', 'Taxonomy', 'Exam Period']])

    else:
        st.write("Your generated files will appear here for download once you click the 'Generate' button.")