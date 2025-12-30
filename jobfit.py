import pandas as pd 
from sklearn.metrics.pairwise import cosine_similarity 
from sentence_transformers import SentenceTransformer 
import ipywidgets as widgets 
from IPython.display import display, clear_output, HTML 
import pdfplumber 
import io 
from openpyxl import Workbook 
from openpyxl.chart import BarChart, Reference 
from base64 import b64encode 
 
# ✅ Load the Sentence Transformer model 
model = SentenceTransformer("all-MiniLM-L6-v2") 
 
# ✅ Session state to manage user information 
session = { 
    "username": None, 
    "authenticated": False, 
} 
 
# ========== Login Page ========== 
username_input = widgets.Text(description="Username:") 
password_input = widgets.Password(description="Password:") 
login_button = widgets.Button(description="🔓 Login", button_style='info') 
login_output = widgets.Output() 
 
# Layout for the login form 
login_form = widgets.VBox([ 
    widgets.HTML("<h2 style='text-align:center;'>👤 JobFit by Infosys</h2>"), 
    username_input, 
    password_input, 
    login_button, 
    login_output 
]) 
login_form.layout.align_items = 'center' 
 
# Main application container 
app_container = widgets.VBox([]) 
app_container.layout.align_items = 'center' 
 
# ========== File Uploaders ========== 
jd_upload = widgets.FileUpload(accept='.txt,.pdf', multiple=True, description="📄 
Upload JD") 
resume_upload = widgets.FileUpload(accept='.txt,.pdf', multiple=True, 
description="📁 Upload CV") 
match_button = widgets.Button(description="🚀 Match Resumes", 
button_style='success') 
download_button = widgets.Button(description="⬇️ Download Excel", 
disabled=True) 
match_output = widgets.Output() 
 
# ========== Text Extraction Function ========== 
def extract_text_from_file(filename, content): 
    """Extract text from uploaded files (PDF or TXT).""" 
    if filename.lower().endswith(".pdf"): 
        with pdfplumber.open(io.BytesIO(content)) as pdf: 
            return "\n".join(page.extract_text() or '' for page in pdf.pages) 
    else: 
        return content.decode("utf-8") 
 
# ========== Resume Matching Logic ========== 
def match_resumes(btn): 
    """Match resumes against job descriptions and display results.""" 
    with match_output: 
        clear_output() 
        if not jd_upload.value or not resume_upload.value: 
            print("❌ Please upload both Job Descriptions and Resumes.") 
            return 
 
        jd_texts, jd_names = [], [] 
        for filename, filedict in jd_upload.value.items(): 
            content = filedict["content"] 
            text = extract_text_from_file(filename, content) 
            jd_texts.append(text) 
            jd_names.append(filename) 
 
        resume_texts, resume_names = [], [] 
        for filename, filedict in resume_upload.value.items(): 
            content = filedict["content"] 
            text = extract_text_from_file(filename, content) 
            resume_texts.append(text) 
            resume_names.append(filename) 
 
        # Encode job descriptions and resumes 
        jd_vectors = model.encode(jd_texts) 
        resume_vectors = model.encode(resume_texts) 
 
        all_results = [] 
        print("🔍 Matching Resumes to Job Descriptions...\n") 
        for jd_name, jd_vector in zip(jd_names, jd_vectors): 
            scores = cosine_similarity([jd_vector], resume_vectors)[0] 
            match_scores = [round(score * 100, 2) for score in scores] 
            df = pd.DataFrame({ 
                "Job Description": [jd_name] * len(resume_names), 
                "Resume Name": resume_names, 
                "ATS Match Score (%)": match_scores 
            }).sort_values(by="ATS Match Score (%)", 
ascending=False).reset_index(drop=True) 
 
            all_results.append(df) 
            print(f"📄 Results for JD: `{jd_name}`") 
            display(df) 
 
        global final_df 
        final_df = pd.concat(all_results, ignore_index=True) 
        download_button.disabled = False 
        print("✅ Matching complete! Click 'Download Excel' to save the results.") 
 
def download_results(btn): 
    """Download the matching results as an Excel file with embedded charts.""" 
    from openpyxl.utils import get_column_letter 
 
    with match_output: 
        clear_output() 
        wb = Workbook() 
        ws = wb.active 
        ws.title = "ATS Match Scores" 
 
        current_row = 1 
 
        for jd_name in final_df['Job Description'].unique(): 
            df_jd = final_df[final_df['Job Description'] == jd_name] 
 
            # Title Row 
            ws.cell(row=current_row, column=1, value=f"Job Description: {jd_name}") 
            current_row += 1 
 
            # Header 
            ws.cell(row=current_row, column=1, value="Resume Name") 
            ws.cell(row=current_row, column=2, value="ATS Match Score (%)") 
            current_row += 1 
 
            # Data Rows 
            start_data_row = current_row 
            for _, row in df_jd.iterrows(): 
                ws.cell(row=current_row, column=1, value=row["Resume Name"]) 
                ws.cell(row=current_row, column=2, value=row["ATS Match Score (%)"]) 
                current_row += 1 
            end_data_row = current_row - 1 
 
            # Create Bar Chart 
            chart = BarChart() 
            chart.title = f"ATS Match for {jd_name}" 
            chart.x_axis.title = "Resume Name" 
            chart.y_axis.title = "Match Score (%)" 
            chart.height = 7  # Optional: adjust chart height 
            chart.width = 15  # Optional: adjust chart width 
 
            categories = Reference(ws, min_col=1, min_row=start_data_row, 
max_row=end_data_row) 
            values = Reference(ws, min_col=2, min_row=start_data_row - 1, 
max_row=end_data_row) 
            chart.add_data(values, titles_from_data=True) 
            chart.set_categories(categories) 
 
            # Add the chart to the sheet 
            chart_position = f"D{start_data_row}" 
            ws.add_chart(chart, chart_position) 
 
            current_row += 2  # Leave gap between sections 
 
        # Save the Excel file 
        excel_filename = "ATS_Match_Scores.xlsx" 
        wb.save(excel_filename) 
 
        # Create download link 
        b64 = b64encode(open(excel_filename, 'rb').read()).decode() 
        display(HTML(f'<a href="data:application/vnd.openxmlformats
officedocument.spreadsheetml.sheet;base64,{b64}" 
download="{excel_filename}">📥 Click here to download the Excel file with 
charts</a>')) 
        print("📊 Excel file with ATS match scores and charts has been created.") 
 
match_button.on_click(match_resumes) 
download_button.on_click(download_results) 
 
# ========== Profile Page ========== 
change_password_input = widgets.Password(description="New Password:") 
submit_password_button = widgets.Button(description="Change Password", 
button_style='warning') 
password_change_output = widgets.Output() 
 
def change_password(btn): 
    """Change the user's password.""" 
    with password_change_output: 
        clear_output() 
        if change_password_input.value.strip(): 
            print("🔐 Password changed successfully (not stored persistently).") 
        else: 
            print("❌ Password cannot be empty.") 
 
submit_password_button.on_click(change_password) 
 
def show_profile_page(): 
    """Display the user's profile page.""" 
    content = widgets.VBox([ 
        widgets.HTML(f"<h3 style='text-align:center;'>👋 Hello, 
{session['username']}</h3>"), 
        widgets.HTML("<h4 style='text-align:center;'>🔑 Change Password</h4>"), 
        change_password_input, 
        submit_password_button, 
        password_change_output 
    ]) 
    content.layout.align_items = 'center' 
    return content 
 
# ========== About Page ========== 
about_content = """ 
* This ATS Resume Matcher is an AI-powered tool to evaluate resumes against job 
descriptions.<br><br> 
* It uses a transformer model to encode both JD and resume content into numerical 
vectors.<br><br> 
* These vectors are compared using cosine similarity to find how well they 
match.<br><br> 
* You can upload multiple JDs and resumes in .txt or .pdf format.<br><br> 
* For each JD, it ranks resumes and provides ATS match scores.<br><br> 
* You can download a summary Excel report.<br><br> 
* Use the Profile tab to manage your account credentials.<br><br> 
* It's fast, interactive, and replicates real-world ATS behavior.<br><br> 
* Ideal for HR, recruiters, or job seekers to evaluate resume fitness.<br><br> 
* This tool runs fully inside a Jupyter Notebook or Google Colab.<br><br> 
""" 
 
about_page = widgets.VBox([ 
    widgets.HTML("<h2 style='text-align:center;'>ℹ️ About</h2>"), 
    widgets.HTML(f"<div style='line-height:1.6;text-align:left'>{about_content}</div>") 
]) 
 
# ========== Home Page ========== 
home_page = widgets.VBox([ 
    widgets.HTML("<h2 style='text-align:center;'>🏠 Welcome to JobFit</h2>"), 
    widgets.HTML("<p style='text-align:center;'>This tool matches resumes to job 
descriptions using AI.<br>Select files and click 'Match Resumes' to get 
started.</p>"), 
    widgets.VBox([jd_upload, resume_upload, match_button, download_button], 
layout=widgets.Layout(align_items='center')), 
    match_output 
]) 
home_page.layout.align_items = 'center' 
 
# ========== Tab Setup ========== 
def show_main_app(): 
    """Set up the main application tabs.""" 
    profile_tab = show_profile_page() 
    tabs = widgets.Tab(children=[home_page, about_page, profile_tab]) 
    tabs.set_title(0, '🏠 Home') 
    tabs.set_title(1, 'ℹ️ About') 
    tabs.set_title(2, '👤 Profile') 
    app_container.children = [tabs] 
 
# ========== Login Button Handler ========== 
def handle_login(btn): 
    """Handle user login.""" 
    with login_output: 
        clear_output() 
        username = username_input.value.strip() 
        password = password_input.value.strip() 
 
        if username and password: 
            session['username'] = username 
            session['authenticated'] = True 
            print(f"✅ Logged in as {username}") 
            login_form.layout.display = 'none' 
            show_main_app() 
        else: 
            print("❌ Username and Password are required.") 
 
login_button.on_click(handle_login) 
 
# ========== Display App ========== 
app = widgets.VBox([login_form, app_container]) 
app.layout.align_items = 'center' 
display(app) 
 
 
 
UI 