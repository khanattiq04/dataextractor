import pdfplumber
import pandas as pd
import re
import os


def extract_data(pdf_path):
    records = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()

            if not text:
                continue

            # Student name
            name_match = re.search(r'Name:\s*(.*?)\s*Father:', text)

            # Father name
            father_match = re.search(r'Father:\s*(.*)', text)

            # Session/Class
            class_match = re.search(r'Session:\s*(.*)', text)

            # Mobile number
            mobile_match = re.search(r'MobileNo:\s*(\d+)', text)

            if name_match:
                student_name = name_match.group(1).strip()
            else:
                student_name = ""

            if father_match:
                father_name = father_match.group(1).split('\n')[0].strip()
            else:
                father_name = ""

            if class_match:
                class_name = class_match.group(1).strip()
            else:
                class_name = ""

            if mobile_match:
                number = mobile_match.group(1)

                # convert 923001234567 -> 03001234567
                if number.startswith("92"):
                    number = "0" + number[2:]

            else:
                number = ""

            if student_name:
                records.append({
                    "Student Name": student_name,
                    "Father Name": father_name,
                    "Class": class_name,
                    "Contact Number": number
                })

    return records


all_records = []

root_folder = "uploads"

for root, dirs, files in os.walk(root_folder):
    for file in files:
        if file.lower().endswith(".pdf"):
            pdf_path = os.path.join(root, file)

            print("Processing:", pdf_path)

            try:
                all_records.extend(extract_data(pdf_path))
            except Exception as e:
                print("Error:", pdf_path)
                print(e)


df = pd.DataFrame(all_records)
print(df.head())
print("Total records:", len(df))

# remove duplicates
df.drop_duplicates(inplace=True)

# append to old excel if exists
import os

try:
    if os.path.exists("output.xlsx") and os.path.getsize("output.xlsx") > 0:
        old_df = pd.read_excel("output.xlsx", engine="openpyxl")
        df = pd.concat([old_df, df]).drop_duplicates()
except Exception:
    print("Existing output.xlsx is invalid. Creating new file.")

df.to_excel("output.xlsx", index=False, engine="openpyxl")

print("Done. Data saved in output.xlsx")