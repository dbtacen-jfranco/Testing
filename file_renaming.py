import os
import pandas as pd
import re
import glob
from pdfquery import PDFQuery

# Declares the path for each folder.
# Specifying this is important so you don't accidentally overwrite the original files.
old_files_path = r'C:\Users\aly.llanes\treasury_files\Old Files'
renamed_files_path = r'C:\Users\aly.llanes\treasury_files\Renamed Files'
xml_files_path = r'C:\Users\aly.llanes\treasury_files\XML Files'

# Gets the list of PDF files in the Old Files folder
file_list = glob.glob(f'{old_files_path}\*.pdf')

# Creates a dataframe for the file_list in preparation for extracting the details from the filenames
files_df = pd.DataFrame(file_list,columns=['file_name'])

# Extracts the details from the filenames
files_df['old_file_names'] = files_df['file_name'].str.split('\\').str.get(-1)
files_df['bir_document'] = files_df['old_file_names'].str.split('_').str.get(0)
files_df['company_short_name'] = files_df['old_file_names'].str.split('_').str.get(-5)
files_df['document_type'] = files_df['old_file_names'].str.split('_').str.get(-4)
files_df['sap_reference_number'] = files_df['old_file_names'].str.split('_').str.get(-3)
files_df['zip_code'] = files_df['old_file_names'].str.split('_').str.get(-2) # need to confirm if this really is the zip code
files_df['date'] = files_df['old_file_names'].str.split('_').str.get(-1).str.split('.').str.get(0).str.split('(').str.get(0)

# Creates a dataframe for the lookup table for company names and the company's short name
company_short_names_df = pd.read_excel('company_names.xlsx')
company_short_names_df.rename(columns={'BILLING ID (INDIRECT/CHILD)': 'vendor_short_name', 'REGISTERED BUSINESS NAME': 'vendor_name'},inplace=True)
company_short_names_df['vendor_name'] = company_short_names_df['vendor_name'].str.upper()

# Extracts the vendor name from each PDF file and creates a dataframe containing the vendor name and file name
vendor_df = pd.DataFrame(columns=['vendor_name','file_name'])
for file in file_list:
    pdf = PDFQuery(f'{file}')
    file_name = file.split('\\')[5].split('.')[0]
    pdf.load()
    pdf.tree.write(f'{xml_files_path}/{file_name}.xml', pretty_print = True)
    vendor_name = pdf.pq('LTTextBoxHorizontal:overlaps_bbox("36.983, 758.46,291.443,768.46")').text()
    data = {'vendor_name':vendor_name,'file_name':file}
    vendor_df = pd.concat([vendor_df, pd.DataFrame(data, index = [0])],ignore_index=True)
    pdf.file.close()

# Joins the files_df and vendor_df
files_df = pd.merge(files_df, vendor_df, how="left", on=['file_name'])

# Joins the files_df and company_names_df
files_df = pd.merge(files_df, company_short_names_df, how="left", on=['vendor_name'])

# Iterates through each row of the files_df dataframe and renames each file
for index, row in files_df.iterrows():
    old_file_name = str(row['file_name'])
    bir_document  = str(row['bir_document'])
    vendor_short_name = str(row['vendor_short_name'])
    company_short_name = str(row['company_short_name'])
    document_type = str(row['document_type'])
    sap_reference_number = str(row['sap_reference_number'])
    zip_code = str(row['zip_code'])
    date = str(row['date'])
    new_file_name = f'{renamed_files_path}\\{bir_document}_{vendor_short_name}_{company_short_name}_{document_type}_{sap_reference_number}_{zip_code}_{date}.pdf' 
    os.rename(old_file_name, new_file_name)