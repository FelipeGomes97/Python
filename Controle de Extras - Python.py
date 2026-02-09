import pandas as pd
import calendar
from datetime import datetime
import xlsxwriter

# --- CONFIGURAÇÕES ---
ANO = datetime.now().year
MES = datetime.now().month
NOME_COLABORADOR = "Felipe Gomes - DBA SQL Server"

# Lista de meses
MESES_PT = [
    "", "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"
]

def gerar_planilha_corrigida(ano, mes):
    # 1. Preparar Calendário
    num_dias = calendar.monthrange(ano, mes)[1]
    dias = [datetime(ano, mes, day) for day in range(1, num_dias + 1)]
    
    # DataFrame
    df = pd.DataFrame({
        'Data': dias,
        'Dia': [d.strftime('%a') for d in dias],
        'Horas Extras': [''] * num_dias,   # Col C
        'Sobreaviso': [''] * num_dias,     # Col D
        'Obs': [''] * num_dias             # Col E
    })

    # Tradução dos dias da semana
    dias_pt = {'Mon': 'Seg', 'Tue': 'Ter', 'Wed': 'Qua', 'Thu': 'Qui', 'Fri': 'Sex', 'Sat': 'Sáb', 'Sun': 'Dom'}
    df['Dia'] = df['Dia'].map(lambda x: dias_pt.get(x, x))

    nome_arquivo = f"Controle_Extras_Sobreaviso_{MESES_PT[mes]}_{ano}.xlsx"
    
    writer = pd.ExcelWriter(nome_arquivo, engine='xlsxwriter')
    workbook = writer.book
    sheet_name = 'Extras e Sobreaviso'
    
    # Dados começam na linha 8 (Index 7) do Excel
    START_ROW = 7 
    df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=START_ROW, header=False)
    worksheet = writer.sheets[sheet_name]

    # ESTILOS
    fmt_titulo = workbook.add_format({'bold': True, 'font_size': 16, 'font_color': '#1F4E78', 'align': 'left', 'valign': 'vcenter'})
    
    # Cards
    fmt_card_label = workbook.add_format({'bold': True, 'font_size': 10, 'font_color': '#666666', 'align': 'center', 'border': 1, 'bg_color': '#E7E6E6'})
    fmt_card_green = workbook.add_format({'bold': True, 'font_size': 14, 'font_color': '#006100', 'bg_color': '#C6EFCE', 'align': 'center', 'border': 1, 'num_format': '[h]:mm'})
    fmt_card_blue = workbook.add_format({'bold': True, 'font_size': 14, 'font_color': '#1F4E78', 'bg_color': '#DDEBF7', 'align': 'center', 'border': 1, 'num_format': '[h]:mm'})
    
    # Tabela
    fmt_header_tbl = workbook.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white', 'align': 'center', 'border': 1, 'valign': 'vcenter'})
    fmt_data = workbook.add_format({'num_format': 'dd/mm', 'align': 'center', 'border': 1})
    fmt_texto_centro = workbook.add_format({'align': 'center', 'border': 1})
    
    # Inputs e FDS
    fmt_input_extra = workbook.add_format({'num_format': '[h]:mm', 'align': 'center', 'border': 1, 'bg_color': '#E2EFDA', 'font_color': '#006100'})
    fmt_input_sobre = workbook.add_format({'num_format': '[h]:mm', 'align': 'center', 'border': 1, 'bg_color': '#DDEBF7', 'font_color': '#1F4E78'})
    fmt_fds = workbook.add_format({'bg_color': '#F2F2F2', 'font_color': '#A6A6A6'})

    # LIMPEZA VISUAL
    worksheet.hide_gridlines(2)
    worksheet.set_column('F:XFD', None, None, {'hidden': True})

    # LAYOUT DO TOPO
    nome_mes_pt = MESES_PT[mes]
    worksheet.write('B2', f"EXTRAS & SOBREAVISO - {nome_mes_pt}/{ano}", fmt_titulo)
    worksheet.write('B3', f"Colaborador: {NOME_COLABORADOR}")

    linha_final = START_ROW + num_dias
    
    # Ranges de Soma
    range_extras = f"C{START_ROW+2}:C{linha_final+1}"
    range_sobreaviso = f"D{START_ROW+2}:D{linha_final+1}"

    # 2. Cards Totais
    worksheet.write('C4', "TOTAL EXTRAS", fmt_card_label)
    worksheet.write_formula('C5', f"=SUM({range_extras})", fmt_card_green)

    worksheet.write('D4', "TOTAL SOBREAVISO", fmt_card_label)
    worksheet.write_formula('D5', f"=SUM({range_sobreaviso})", fmt_card_blue)

    # TABELA DE DADOS
    colunas = df.columns.values
    for col_num, value in enumerate(colunas):
        worksheet.write(START_ROW, col_num, value, fmt_header_tbl)

    # Congelar painéis
    worksheet.freeze_panes(START_ROW + 1, 0)

    for i in range(num_dias):
        row_idx = START_ROW + 1 + i
        dia_semana = df.iloc[i]['Dia']
        
        # Formato padrão
        estilo_linha_data = fmt_data
        estilo_linha_texto = fmt_texto_centro
        
        # Aplicar cor diferenciada se for Fim de Semana
        if dia_semana in ['Sáb', 'Dom']:
            estilo_linha_data = workbook.add_format({'num_format': 'dd/mm', 'align': 'center', 'border': 1, 'bg_color': '#F2F2F2'})
            estilo_linha_texto = workbook.add_format({'align': 'center', 'border': 1, 'bg_color': '#F2F2F2'})

        worksheet.write_datetime(row_idx, 0, df.iloc[i]['Data'], estilo_linha_data)
        worksheet.write(row_idx, 1, dia_semana, estilo_linha_texto)
        
        # C e D (Inputs vazios para preenchimento)
        worksheet.write(row_idx, 2, '', fmt_input_extra)
        worksheet.write(row_idx, 3, '', fmt_input_sobre)
        worksheet.write(row_idx, 4, '', estilo_linha_texto)

    # Larguras das colunas
    worksheet.set_column('A:B', 12) 
    worksheet.set_column('C:D', 20) 
    worksheet.set_column('E:E', 40) 

    writer.close()
    print(f"Planilha gerada com sucesso: {nome_arquivo}")

if __name__ == "__main__":
    gerar_planilha_corrigida(ANO, MES)