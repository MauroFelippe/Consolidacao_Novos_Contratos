import pandas as pd
import os
import glob
import re
from datetime import datetime

def consolidar_arquivos_mensais():
    """
    Consolida os arquivos mensais em um único Excel formatado
    e cria abas: 'Consolidado', 'Totais' e 'Dashboard'.
    Totais: agrupado por CCEE, mantendo Empresa_contraparte (primeira ocorrência).
    """
    pasta_arquivos = r"V:\GTC\Mauro\Novos Contratos\2025"
    arquivo_consolidado = os.path.join(pasta_arquivos, "Pagamentos_Consolidado.xlsx")
    
    # Localiza arquivos
    padrao_arquivo = os.path.join(pasta_arquivos, "Pagamentos *.xlsx")
    arquivos_encontrados = glob.glob(padrao_arquivo)
    arquivos_encontrados = [arq for arq in arquivos_encontrados if "Consolidado" not in arq]
    
    if not arquivos_encontrados:
        print("❌ Nenhum arquivo mensal encontrado!")
        return None
    
    dataframes = []
    for arquivo in arquivos_encontrados:
        try:
            nome_arquivo = os.path.basename(arquivo)
            match = re.search(r"Pagamentos (\d{2})\.(\d{4})\.xlsx", nome_arquivo)
            
            if match:
                mes, ano = match.groups()
                competencia_formatada = f"{mes}/{ano}"
                
                df = pd.read_excel(arquivo)
                df['Arquivo_Origem'] = nome_arquivo
                df['Mes_Ref'] = int(mes)
                df['Ano_Ref'] = int(ano)
                df['Data_Consolidacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
                df['Competencia_Formatada'] = competencia_formatada
                dataframes.append(df)
        except Exception as e:
            print(f"❌ Erro ao processar {arquivo}: {str(e)}")
    
    if not dataframes:
        print("❌ Nenhum arquivo foi processado com sucesso!")
        return None
    
    # Consolida
    df_consolidado = pd.concat(dataframes, ignore_index=True)
    # Ordena antes de remover Mes_Ref
    if 'Ano_Ref' in df_consolidado.columns and 'Mes_Ref' in df_consolidado.columns:
        df_consolidado = df_consolidado.sort_values(['Ano_Ref', 'Mes_Ref'])
    else:
        df_consolidado = df_consolidado.sort_index()

    # Remove a coluna Mes_Ref (se existir)
    if "Mes_Ref" in df_consolidado.columns:
        df_consolidado = df_consolidado.drop(columns=["Mes_Ref"])

    # Normaliza nome da coluna Valor Relatório, caso exista sem o (RV)
    if "Valor Relatório" in df_consolidado.columns and "Valor Relatório (RV)" not in df_consolidado.columns:
        df_consolidado = df_consolidado.rename(columns={"Valor Relatório": "Valor Relatório (RV)"})

    # Reordena colunas: Empresa_contraparte -> C (índice 2), SAP -> última
    cols = list(df_consolidado.columns)
    if "Empresa_contraparte" in cols:
        cols.remove("Empresa_contraparte")
        # insere na posição C (índice 2)
        insert_pos = 2 if len(cols) >= 2 else len(cols)
        cols.insert(insert_pos, "Empresa_contraparte")
    if "SAP" in cols:
        cols.remove("SAP")
        cols.append("SAP")
    # aplica reordenação (só se a lista tiver elementos válidos)
    # preserva colunas existentes na ordem calculada
    cols_final = [c for c in cols if c in df_consolidado.columns]
    df_consolidado = df_consolidado[cols_final]

    # Salva consolidade preliminar
    df_consolidado.to_excel(arquivo_consolidado, index=False)

    # === Formatação e novas abas ===
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference

    wb = load_workbook(arquivo_consolidado)
    ws = wb.active
    ws.title = "Consolidado"
    ws.freeze_panes = "A2"

    # Estilos
    header_fill = PatternFill(start_color="009A93", end_color="009A93", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    center_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

    # Cabeçalhos (lista para referência)
    headers = [cell.value for cell in ws[1]]

    # Identifica índices (1-based) das colunas monetárias e da diferença
    currency_names = ["Valor Relatório (RV)", "Total R$", "Diferença R$"]
    idx_currency = {name: headers.index(name) + 1 for name in currency_names if name in headers}
    idx_diferenca = headers.index("Diferença R$") + 1 if "Diferença R$" in headers else None

    # Formatação do Consolidado
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = header_font
            cell.alignment = center_align
            cell.border = thin_border

    # Aplica formato moeda nas colunas detectadas
    for name, col_idx in idx_currency.items():
        for r in range(2, ws.max_row + 1):
            c = ws.cell(row=r, column=col_idx)
            try:
                c.number_format = 'R$ #,##0.00'
            except:
                pass

    # Destaque para Diferença
    if idx_diferenca:
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=idx_diferenca)
            try:
                valor = float(cell.value) if cell.value is not None else 0.0
                if abs(valor) > 1:
                    cell.fill = red_fill
                elif valor == 0:
                    cell.fill = green_fill
            except:
                pass

    # Ajusta largura das colunas
    for col_cells in ws.columns:
        max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 50)

    # === Aba Totais (agrupar por CCEE, mantendo Empresa_contraparte) ===
    ws_totais = wb.create_sheet("Totais")

    # Prepara df_totais: agrupa por CCEE e soma as colunas monetárias, pega primeira Empresa_contraparte
    # Garante que as colunas existam antes de usar
    monetarias = []
    for col_name in ["Total R$", "Valor Relatório (RV)", "Diferença R$"]:
        if col_name in df_consolidado.columns:
            monetarias.append(col_name)

    if "CCEE" in df_consolidado.columns:
        if "Empresa_contraparte" in df_consolidado.columns:
            def primeiro_valor_ou_vazio(s):
                s2 = s.dropna().astype(str)
                return s2.iloc[0] if not s2.empty else ""
            agg_dict = {"Empresa_contraparte": primeiro_valor_ou_vazio}
            for m in monetarias:
                agg_dict[m] = "sum"
            df_totais = df_consolidado.groupby("CCEE").agg(agg_dict).reset_index()
            # Reordena colunas para Totais: CCEE, Empresa_contraparte, (monetárias...)
            col_ord = ["CCEE", "Empresa_contraparte"] + [m for m in monetarias]
            df_totais = df_totais[[c for c in col_ord if c in df_totais.columns]]
        else:
            # Se não existe empresa_contraparte, apenas soma por CCEE
            agg_dict = {m: "sum" for m in monetarias}
            df_totais = df_consolidado.groupby("CCEE").agg(agg_dict).reset_index()
    else:
        # fallback: cria df_totais vazio com colunas esperadas
        cols_expected = ["CCEE", "Empresa_contraparte"] + monetarias
        df_totais = pd.DataFrame(columns=cols_expected)

    # Escreve Totais no sheet
    headers_tot = list(df_totais.columns)
    ws_totais.append(headers_tot)
    for col_idx, header in enumerate(headers_tot, start=1):
        cell = ws_totais.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border

    for row in df_totais.itertuples(index=False):
        ws_totais.append(row)

    # Formata Totais: moeda para colunas monetárias
    # detecta index das colunas
    headers_ws_tot = [cell.value for cell in ws_totais[1]]
    for col_idx, header in enumerate(headers_ws_tot, start=1):
        for r in range(2, ws_totais.max_row + 1):
            cell = ws_totais.cell(row=r, column=col_idx)
            cell.alignment = center_align
            cell.border = thin_border
            if header in monetarias:
                try:
                    cell.number_format = 'R$ #,##0.00'
                except:
                    pass

    for col_cells in ws_totais.columns:
        max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws_totais.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 50)

    # === Aba Dashboard (por CCEE - usando df_totais) ===
    ws_dash = wb.create_sheet("Dashboard")
    ws_dash["A1"] = "📊 Dashboard - Diferença por CCEE"
    ws_dash["A1"].font = Font(bold=True, size=14, color="009A93")

    # Cabeçalho para dashboard
    ws_dash["A2"] = "CCEE"
    ws_dash["B2"] = "Diferença R$"
    for cell in ws_dash[2]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border

    # Preenche dados (começa em linha 3)
    for i, (_, row) in enumerate(df_totais.iterrows(), start=3):
        ws_dash.cell(row=i, column=1, value=row.get("CCEE", ""))
        ws_dash.cell(row=i, column=2, value=row.get("Diferença R$", 0))
        ws_dash.cell(row=i, column=2).number_format = 'R$ #,##0.00'

    # Cria gráfico
    chart = BarChart()
    chart.title = "Diferença por CCEE"
    chart.y_axis.title = "Diferença R$"
    chart.x_axis.title = "CCEE"

    if df_totais.shape[0] > 0:
        data = Reference(ws_dash, min_col=2, min_row=2, max_row=2 + df_totais.shape[0])
        cats = Reference(ws_dash, min_col=1, min_row=3, max_row=2 + df_totais.shape[0])
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        ws_dash.add_chart(chart, "D2")

    wb.save(arquivo_consolidado)
    print(f"✅ Arquivo salvo com abas 'Consolidado', 'Totais' (por CCEE com Empresa_contraparte) e 'Dashboard': {arquivo_consolidado}")
    return df_consolidado

if __name__ == "__main__":
    print("🚀 Iniciando consolidação dos arquivos mensais...")
    consolidar_arquivos_mensais()
