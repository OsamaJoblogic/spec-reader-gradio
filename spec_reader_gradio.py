# spec_reader_gradio.py
import openpyxl
import tempfile
import csv
import gradio as gr
import pandas as pd


def process_excel(filepath):
    wb = openpyxl.load_workbook(filepath)
    form_spec = wb['Form Spec']

    values = [[form_spec.cell(row=i, column=j).value
               for j in range(1, form_spec.max_column + 1)]
              for i in range(1, form_spec.max_row + 1)]

    # Find indexes
    input_index = None
    for i, row in enumerate(values):
        if row[0] and "page" in row[0].lower():
            input_index = i
            break

    company_index = None
    for i, row in enumerate(values):
        if 'Company Name' in row:
            company_index = i
            break

    mandatory_index = None
    for i, row in enumerate(values):
        if 'Mandatory' in row:
            mandatory_index = i
            break

    mandatory_index_sub_index = None
    for i, row in enumerate(values[mandatory_index]):
        if 'Mandatory' in row:
            mandatory_index_sub_index = i
            break

    result = []
    question_number = 0
    page_number = None

    for row in values[input_index:]:
        mandatory_value = row[mandatory_index_sub_index]
        question_value = row[mandatory_index_sub_index + 1]
        type_value = row[mandatory_index_sub_index + 2]
        other_info_value = row[mandatory_index_sub_index + 3]

        if type_value and type_value in ['Dropdown', 'Radio Buttons']:
            other_info_value = ",".join(
                part.strip() for part in other_info_value.split(",")
            )

        if row[0] and "page" in row[0].lower():
            page_type = row[mandatory_index_sub_index + 4]
            page_type = 1 if (page_type and "grid" in page_type.lower()) else 0
            question_number = 0
            result.append({
                'Page': f"Page{row[0].split(' ')[2]}",
                'Title': row[1],
                'Type': page_type
            })
            page_number = row[0].split(' ')[2]
        elif not type_value or type_value in ['--', '-']:
            continue
        else:
            question_number += 1
            result.append({
                'Mandatory': mandatory_value if mandatory_value else "None",
                'Question': question_value if question_value else "None",
                'Type': type_value if type_value else "None",
                'Other Info': other_info_value if other_info_value else "None",
                'Question Id': 'p' + str(page_number) + 'q' + str(question_number)
            })

    def form_type_generator(company_name, label_name):
        form_type = ''
        for value in company_name.split(' '):
            if value:
                form_type += value[0]
        for value in label_name.split(' '):
            if value:
                form_type += value[0]
        return form_type

    def form_details_generator():
        form_details = {
            'Company Name': '',
            'Label Name': '',
            'Form Type': '',
            'Multiple per visit': 0,
        }
        for row in values[company_index: mandatory_index]:
            for i, column in enumerate(row):
                if column == 'Company Name':
                    form_details['Company Name'] = row[i + 1]
                if column == 'Label Name':
                    form_details['Label Name'] = row[i + 1]
                if column == 'Multiple per visit?':
                    form_details['Multiple per visit'] = 1 if row[i + 1] == 'Yes' else 0

        form_details['Form Type'] = form_type_generator(
            form_details['Company Name'], form_details['Label Name']
        )
        return form_details

    form_details = form_details_generator()
    result.insert(0, form_details)

    # Save to temp CSV
    tmp_csv = tempfile.NamedTemporaryFile(delete=False, suffix=".csv")
    with open(tmp_csv.name, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        for row in result:
            writer.writerow([row])

    # Load CSV back into DataFrame for preview (first 10 rows)
    preview_df = pd.read_csv(tmp_csv.name, header=None).head(10)

    return preview_df, tmp_csv.name


# Gradio Interface
with gr.Blocks() as demo:
    gr.Markdown("# Spec to CSV Generator")

    inp = gr.File(label="Upload Excel file (.xlsx)", type="filepath")
    preview_table = gr.Dataframe(label="CSV Preview (first 10 rows)")
    out_file = gr.File(label="Download Full CSV")

    inp.change(process_excel, inputs=inp, outputs=[preview_table, out_file])

if __name__ == "__main__":
    demo.launch()
