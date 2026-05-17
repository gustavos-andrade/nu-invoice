# Import libraries
import pandas as pd
from pypdf import PdfReader
import os
from io import StringIO
import pdfplumber
import re

# Load the table with TICKER, NAME AND CNPJ of brazilian companies
b3_companies = pd.read_csv('companies_b3.csv', sep=';')

# Check files
invoice = os.listdir('invoice')[0]

path = 'invoice/' + invoice

# Read PDF file
pdf = PdfReader(path)

table_rows = []

with pdfplumber.open(path) as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        page_number = text[text.find('/2025')+6:text.find('Rua')].replace('\n','').strip()
        cleaned_text = ""
        if page_number == '1 / 1':
            cleaned_text = text[text.find('Mercado'):text.find('Resumo dos Negócios')]
        elif page_number == '1 / 2':
            cleaned_text = text[text.find('Mercado'):]
        else:
            pass
        to_remove = [" CI", " ER", "@", "#", r"R\$", " NM", " ON", " UNT", " N2", " ED", " ES", " PN", " F11", " N1", " EX"]
        pattern = "|".join(to_remove)
        cleaned_text = re.sub(pattern, '', cleaned_text).strip()
        date = text[text.find('.br ')+4:text.find('1 ')].split()[0]  # Extracting the date
        invoice = text[text.find('BR ')+3:text.find('\nNome')]   
        lines = cleaned_text.strip().split('\n')
        
        # 2. Extracting rows (excluding the header line)
        for line in lines[1:]:
            row_data = line.split()
            # We append the extracted date and invoice to each row list here
            row_data.append(date)
            row_data.append(invoice)
            table_rows.append(row_data)

columns = ['MERCADO', 'C/V', 'TIPO MERCADO', 'TICKER', 'QTD', 'VALOR', 'TOTAL', 'D/C', 'DATE', 'INVOICE']

final_df = pd.DataFrame(table_rows, columns=columns)

final_df['TICKER'] = final_df['TICKER'].str.replace('3F', '3').str.replace('4F', '4').str.replace('11F', '11')

final_df['QTD'] = final_df['QTD'].astype(int)

final_df['VALOR'] = final_df['VALOR'].str.replace('R$', '').str.replace('.', '').str.replace(',', '.').astype(float)

final_df['TOTAL'] = final_df['TOTAL'].str.replace('R$', '').str.replace('.', '').str.replace(',', '.').astype(float)

final_df.to_csv('final_df.csv', index=False)

columns = ['QTD', 'VALOR', 'TOTAL']

# Making the sold stocks as negative values
final_df[columns] = final_df.apply(lambda row:row[columns] * -1 if row['C/V'] == 'V' else row[columns], axis=1)

# Grouping the stocks by ticker
summary = final_df.groupby('TICKER', as_index=False)[['QTD', 'TOTAL']].sum()

summary['PMEDIO'] = summary['TOTAL']/summary['QTD']

summary = pd.merge(summary, b3_companies, on='TICKER', how='left')

summary['OBSERVACAO'] = summary['QTD'].astype(str) + " AÇÕES/COTAS DE " + summary['EMPRESA'].astype(str) + ', CNPJ ' + summary['CNPJ'].astype(str) + ', AO PREÇO MÉDIO DE R$ ' + round(summary['PMEDIO'],2).astype(str)

with pd.ExcelWriter('nubank_pmedio.xlsx', engine='openpyxl') as writer:
    final_df.to_excel(writer, sheet_name='Negociacoes', index=False)
    summary.to_excel(writer, sheet_name='PMedio', index=False)