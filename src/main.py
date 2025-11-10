import camelot
import pandas as pd
import xlsxwriter

print("input the filename, ex: 2025_q1")
input = input()

try:
    tables = camelot.read_pdf(f'inputs/{input}.pdf', pages='15,18,20,22,23,24,28', 
                            layout_kwargs={'detect_vertical': True, 'all_texts': True}, 
                            flavor='stream', flag_size=True, 
                            edge_tol=900, row_tol=10, column_tol=15)

    writer = pd.ExcelWriter(f'outputs/{input}.xlsx', engine='xlsxwriter')
    workbook = writer.book

    header_format = workbook.add_format({
        'bold': True,
        'text_wrap': True,
        'valign': 'top',
        'fg_color': '#D7E4BD',
        'border': 1
    })

    cell_format = workbook.add_format({
        'border': 1,
        'align': 'left',
        'valign': 'vcenter'
    })

    number_format = workbook.add_format({
        'border': 1,
        'num_format': '#,##0.00'
    })

    for i, table in enumerate(tables):
        df = table.df
        sheet_name = f'Table {i+1}'
        df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=1)
        
        worksheet = writer.sheets[sheet_name]
        
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
        
        for col_num, col in enumerate(df.columns):
            max_length = max(
                df[col].astype(str).map(len).max(),
                len(str(col))
            )
            worksheet.set_column(col_num, col_num, min(max_length + 2, 50))

    writer.close()
    print(f'Tables exported to outputs/{input}.xlsx')
except:
    print(f"Could not find file: {input}")