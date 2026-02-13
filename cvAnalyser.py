import os
import tkinter as tk
from tkinter import filedialog
from openai import OpenAI
from openpyxl import Workbook, load_workbook

# ------------------ OpenAI Client ------------------
key_file = "D:\\personal\\openAi\\Resources\\DevelopmentKey.txt"  # Path to your key file
if not os.path.exists(key_file):
    raise FileNotFoundError(f"API key file not found: {key_file}")

with open(key_file, "r") as f:
    api_key = f.read().strip()

client = OpenAI(
    api_key=os.environ.get("OPENAI_API_KEY") or api_key
)

# ---------------- OpenAI CV Analysis ----------------
def analyze_cv(cv_text):
    prompt = f"""
You are an expert HR analyst.

Extract information from the CV and return STRICTLY in this format:

NAME:
EDUCATION:
EXPERIENCE SUMMARY:
KEY SKILLS:
TECHNICAL CAPABILITIES:
SOFT SKILLS:
SUGGESTED JOB ROLES:

CV TEXT:
{cv_text}
"""

    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[
            {"role": "system", "content": "You extract CV data accurately."},
            {"role": "user", "content": prompt}
        ],
        temperature=0.2
    )

    return response.choices[0].message.content

# ---------------- Parse AI Output ----------------
def parse_response(text):
    data = {
        "Name": "",
        "Education": "",
        "Experience Summary": "",
        "Key Skills": "",
        "Technical Capabilities": "",
        "Soft Skills": "",
        "Suggested Job Roles": ""
    }

    current_key = None
    for line in text.splitlines():
        line = line.strip()
        for key in data:
            if line.upper().startswith(key.upper()):
                current_key = key
                data[key] = line.split(":", 1)[1].strip()
                break
        else:
            if current_key and line:
                data[current_key] += " " + line

    return data

# ---------------- Excel Handling ----------------
def save_to_excel(filename, data):
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    if not os.path.exists(filename):
        wb = Workbook()
        ws = wb.active
        ws.title = "CV Analysis"
        ws.append(list(data.keys()))
    else:
        wb = load_workbook(filename)
        ws = wb.active

    ws.append(list(data.values()))
    wb.save(filename)

# ---------------- Load CV ----------------
def select_cv_file():
    root = tk.Tk()       # Create Tkinter root
    root.withdraw()      # Hide empty window
    file_path = filedialog.askopenfilename(
        title="Select CV Text File",
        filetypes=[("Text Files", "*.txt")]
    )
    return file_path

# ---------------- Main ----------------
def main():
    excel_name = input("Enter Excel file name (without .xlsx): ").strip()

    if not excel_name:
        print("❌ Excel file name required.")
        return

    print("Select file form Dialog Box!!!")
    cv_file = select_cv_file()
    if not cv_file:
        print("❌ No CV selected.")
        return

    with open(cv_file, "r", encoding="utf-8") as f:
        cv_text = f.read()

    print("\n⏳ Analyzing CV...\n")
    ai_output = analyze_cv(cv_text)

    parsed_data = parse_response(ai_output)
    save_to_excel(excel_name, parsed_data)

    print("✅ CV successfully analyzed and saved to Excel.")
    print(f"📁 File: {excel_name}.xlsx")

if __name__ == "__main__":
    main()