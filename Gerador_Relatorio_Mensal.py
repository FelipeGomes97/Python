import pandas as pd
import os
import shutil
import tkinter as tk
from tkinter import filedialog
import xlsxwriter

print("--- GERADOR DE DASHBOARD ---")

# 1. SELEÇÃO DO ARQUIVO
root = tk.Tk()
root.withdraw()
print("Selecione o arquivo CSV/Excel na janela...")
caminho_arquivo = filedialog.askopenfilename()

if not caminho_arquivo:
    print("Cancelado.")
    exit()

print(f"📂 Processando: {caminho_arquivo}")

try:
    # 2. TRATAMENTO DO ARQUIVO
    caminho_temp = caminho_arquivo + ".temp.xlsx"
    shutil.copyfile(caminho_arquivo, caminho_temp)
    
    # Lê sem cabeçalho para achar a linha certa
    df_raw = pd.read_excel(caminho_temp, header=None, engine='openpyxl')
    os.remove(caminho_temp)

    # Localiza cabeçalho
    header_idx = -1
    for i, row in df_raw.iterrows():
        linha_str = str(row.values)
        if "Assunto" in linha_str and "Identificação" in linha_str:
            header_idx = i
            break
            
    if header_idx == -1: raise Exception("Cabeçalho não encontrado.")

    # Reconstrói DataFrame
    novos_headers = df_raw.iloc[header_idx]
    df = df_raw[header_idx + 1:].copy()
    df.columns = novos_headers
    df.reset_index(drop=True, inplace=True)
    df.columns = df.columns.astype(str).str.strip()

    # 3. CLASSIFICAÇÃO
    def classificar_macro(assunto):
        s = str(assunto).lower()
        if "zabbix server" in s: return "Infraestrutura & Redes" 
        if "zbx database" in s: return "Banco de Dados"
        return "Solicitações Gerais"

    def classificar_detalhe(row):
        assunto = str(row['Assunto']).lower()
        macro = row['Categoria']
        
        if "Banco" in macro:
            if "job" in assunto and "failed" in assunto: return "Falha de Job SQL"
            if "log usage" in assunto: return "Log File Full"
            if "space is" in assunto or "disk" in assunto: return "Disco/Storage Cheio"
            if "alwayson" in assunto or "replica" in assunto: return "AlwaysOn/Availability Group"
            if "cpu" in assunto: return "High CPU (SQL)"
            return "Outros - Banco"
        elif "Infra" in macro:
            if "cpu" in assunto: return "High CPU (OS)"
            if "ping" in assunto or "unavailable" in assunto or "link" in assunto: return "Conectividade/Rede"
            if "service" in assunto: return "Serviço Windows Parado"
            if "nobreak" in assunto or "battery" in assunto: return "Energia/Nobreak"
            return "Outros - Infra"
        else:
            if "script" in assunto: return "Script"
            if "restore" in assunto: return "Restore de Base"
            if "acesso" in assunto: return "Gestão de Acessos"
            return "Sustentação/N1"

    df['Categoria'] = df['Assunto'].apply(classificar_macro)
    df['Motivo_Detalhado'] = df.apply(classificar_detalhe, axis=1)

    # 4. PREPARAÇÃO DOS DADOS
    resumo_macro = df['Categoria'].value_counts().reset_index()
    resumo_macro.columns = ['Categoria', 'Chamados']
    
    resumo_detalhe = df.groupby('Motivo_Detalhado').size().reset_index(name='Chamados')
    resumo_detalhe = resumo_detalhe.sort_values(by='Chamados', ascending=False).head(10)

    contagem_assuntos_reais = df['Assunto'].value_counts().reset_index()
    contagem_assuntos_reais.columns = ['Assunto Original', 'Quantidade']

    # 5. GERAÇÃO DO EXCEL
    pasta = os.path.dirname(caminho_arquivo)
    saida = os.path.join(pasta, "Dashboard_Incidentes_DBA.xlsx")

    writer = pd.ExcelWriter(saida, engine='xlsxwriter')
    workbook = writer.book

    # Formatações
    fmt_header = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#1F4E78', 'border': 1})
    fmt_cell = workbook.add_format({'border': 1})
    fmt_title = workbook.add_format({'bold': True, 'font_size': 16, 'font_color': '#1F4E78'})

    # --- ABA 1: DASHBOARD EXECUTIVO ---
    ws_dash = workbook.add_worksheet("Dashboard")
    ws_dash.hide_gridlines(2) 
    ws_dash.write('B2', f"Relatório de Incidentes - Total: {len(df)}", fmt_title)

    ws_dash.write('B5', "Distribuição por Área", fmt_header)
    ws_dash.write('C5', "Qtd", fmt_header)
    row = 5
    for i, linha in resumo_macro.iterrows():
        ws_dash.write(row, 1, linha['Categoria'], fmt_cell)
        ws_dash.write(row, 2, linha['Chamados'], fmt_cell)
        row += 1

    chart_donut = workbook.add_chart({'type': 'doughnut'})
    chart_donut.add_series({
        'name': 'Distribuição',
        'categories': ['Dashboard', 5, 1, row-1, 1],
        'values':     ['Dashboard', 5, 2, row-1, 2],
        'data_labels': {'percentage': True, 'bold': True},
    })
    ws_dash.insert_chart('E5', chart_donut)

    start_row_det = 22
    ws_dash.write(f'B{start_row_det}', "Top 10 Categorias (Agrupado)", fmt_header)
    ws_dash.write(f'C{start_row_det}', "Qtd", fmt_header)
    row = start_row_det
    for i, linha in resumo_detalhe.iterrows():
        ws_dash.write(row, 1, linha['Motivo_Detalhado'], fmt_cell)
        ws_dash.write(row, 2, linha['Chamados'], fmt_cell)
        row += 1

    chart_bar = workbook.add_chart({'type': 'bar'})
    chart_bar.add_series({
        'categories': ['Dashboard', start_row_det, 1, row-1, 1],
        'values':     ['Dashboard', start_row_det, 2, row-1, 2],
        'fill':       {'color': '#2F75B5'},
    })
    ws_dash.insert_chart('E22', chart_bar) 

    # --- ABA 2: CONTAGEM POR ASSUNTO ---
    ws_contagem = workbook.add_worksheet("Contagem por Assunto")
    ws_contagem.hide_gridlines(2)
    
    ws_contagem.write('B2', "CONTAGEM POR ASSUNTO", fmt_title)
    
    # Não precisamos escrever os cabeçalhos manualmente se usarmos o estilo de tabela
    # ws_contagem.write('B4', "Assunto Original (Do Chamado)", fmt_header)
    # ws_contagem.write('C4', "Qtd", fmt_header)
    
    row_idx = 4
    for i, linha in contagem_assuntos_reais.iterrows():
        # Usamos write_string e write_number para não sobrescrever o formato da tabela
        ws_contagem.write_string(row_idx, 1, str(linha['Assunto Original']))
        ws_contagem.write_number(row_idx, 2, linha['Quantidade'])
        row_idx += 1
        
    ws_contagem.set_column('B:B', 60)
    ws_contagem.set_column('C:C', 10)
    
    # Transforma em tabela Excel COM ESTILO AZUL
    if len(contagem_assuntos_reais) > 0:
        ws_contagem.add_table(3, 1, 3 + len(contagem_assuntos_reais), 2, 
                             {'columns': [{'header': 'Assunto Original'}, {'header': 'Qtd'}],
                              'style': 'Table Style Medium 2'})

    # --- ABAS DE DADOS (COM LISTRAS FORÇADAS) ---
    cols_export = ['Identificação da solicitação', 'Assunto', 'Data de criação', 'Técnico', 'Categoria']
    cols_validas = [c for c in cols_export if c in df.columns]

    for cat in df['Categoria'].unique():
        nome_aba = cat[:30].replace("/", "-")
        df_cat = df[df['Categoria'] == cat][cols_validas]
        df_cat.to_excel(writer, sheet_name=nome_aba, index=False)
        worksheet = writer.sheets[nome_aba]
        worksheet.set_column(0, len(cols_validas), 20)
        
        # Força o estilo azul nas abas de dados também
        (max_row, max_col) = df_cat.shape
        options = {'columns': [{'header': col} for col in df_cat.columns],
                   'style': 'Table Style Medium 2'} # <--- AQUI TAMBÉM
        worksheet.add_table(0, 0, max_row, max_col - 1, options)

    writer.close()
    print(f"\n✅ DASHBOARD GERADO\nArquivo: {saida}")

except Exception as e:
    print(f"\n❌ Erro: {e}")
    if 'caminho_temp' in locals() and os.path.exists(caminho_temp):
        os.remove(caminho_temp)