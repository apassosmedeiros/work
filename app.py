
import io
import re
from pathlib import Path

import pdfplumber
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, PieChart, Reference

st.set_page_config(
    page_title="Auditoria de Benefícios Online",
    page_icon="📊",
    layout="wide"
)

def br_to_float(valor: str) -> float:
    return float(valor.replace(".", "").replace(",", "."))

def extrair_dados_pdf(pdf_bytes: bytes):
    reg_nome = re.compile(r"Beneficiário:\s*(.+)")
    reg_cpf = re.compile(r"CPF:\s*(\d{3}\.\d{3}\.\d{3}-\d{2})")
    reg_matricula = re.compile(r"Cadastro:\s*(\d+)")
    reg_medica_t = re.compile(r"ASSIT MEDICA SULAMERICA T\s+([\d\.,]+)")
    reg_copart = re.compile(r"COPARTIC SULAMERICA\s+([\d\.,]+)")
    reg_odonto_t = re.compile(r"ASSIT ODONTO SULAMERICA T\s+([\d\.,]+)")
    reg_titular = re.compile(r"Titular\s+([\d\.,]+)")

    dados = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pagina_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            if not text.strip():
                continue

            nome_match = reg_nome.search(text)
            cpf_match = reg_cpf.search(text)
            matricula_match = reg_matricula.search(text)
            medica_match = reg_medica_t.search(text)
            copart_match = reg_copart.search(text)
            odonto_match = reg_odonto_t.search(text)
            titular_match = reg_titular.search(text)

            nome = nome_match.group(1).strip() if nome_match else ""
            cpf = cpf_match.group(1).strip() if cpf_match else ""
            matricula = matricula_match.group(1).strip() if matricula_match else ""

            assist_medica_t = br_to_float(medica_match.group(1)) if medica_match else 0.0
            copartic = br_to_float(copart_match.group(1)) if copart_match else 0.0
            assist_odonto_t = br_to_float(odonto_match.group(1)) if odonto_match else 0.0
            titular = br_to_float(titular_match.group(1)) if titular_match else None

            soma = assist_medica_t + copartic + assist_odonto_t

            if titular is None:
                diferenca = None
                status = "Sem titular"
                classificacao = "Sem desvio"
            else:
                diferenca = round(soma - titular, 2)
                status = "OK" if abs(diferenca) < 0.01 else "Divergente"
                if status != "Divergente":
                    classificacao = "Sem desvio"
                elif abs(diferenca) <= 50:
                    classificacao = "Leve"
                elif abs(diferenca) <= 200:
                    classificacao = "Moderada"
                else:
                    classificacao = "Crítica"

            dados.append({
                "Página": pagina_num,
                "Matrícula": matricula,
                "CPF": cpf,
                "Nome do colaborador": nome,
                "Assistência médica SulAmérica T": assist_medica_t,
                "Copartic SulAmérica": copartic,
                "Assist odonto SulAmérica T": assist_odonto_t,
                "Soma benefícios": soma,
                "Titular": titular,
                "Diferença": diferenca,
                "Status": status,
                "Classificação": classificacao,
            })
    return dados

def gerar_excel_nivel2(dados):
    wb = Workbook()
    ws = wb.active
    ws.title = "Análise"

    dark_fill = PatternFill("solid", fgColor="1F4E78")
    teal_fill = PatternFill("solid", fgColor="0F766E")
    green_fill = PatternFill("solid", fgColor="C6E0B4")
    red_fill = PatternFill("solid", fgColor="F4CCCC")
    yellow_fill = PatternFill("solid", fgColor="FFF2CC")
    orange_fill = PatternFill("solid", fgColor="FCE5CD")
    blue_fill = PatternFill("solid", fgColor="DDEBF7")
    white_font = Font(color="FFFFFF", bold=True)
    bold_font = Font(bold=True)
    thin = Side(style="thin", color="D9D9D9")
    border_bottom = Border(bottom=thin)

    headers = [
        "Página", "Matrícula", "CPF", "Nome do colaborador",
        "Assistência médica SulAmérica T", "Copartic SulAmérica",
        "Assist odonto SulAmérica T", "Soma benefícios", "Titular",
        "Diferença", "Status", "Classificação"
    ]
    ws.append(headers)

    for row in dados:
        ws.append([row.get(h) for h in headers])

    for c in ws[1]:
        c.fill = dark_fill
        c.font = white_font
        c.alignment = Alignment(horizontal="center")
        c.border = border_bottom

    col_idx = {h: i + 1 for i, h in enumerate(headers)}
    for row in range(2, ws.max_row + 1):
        for nome_col in [
            "Assistência médica SulAmérica T", "Copartic SulAmérica",
            "Assist odonto SulAmérica T", "Soma benefícios", "Titular", "Diferença"
        ]:
            ws.cell(row=row, column=col_idx[nome_col]).number_format = '#,##0.00'
        ws.cell(row=row, column=col_idx["Status"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=col_idx["Classificação"]).alignment = Alignment(horizontal="center")

        status_cell = ws.cell(row=row, column=col_idx["Status"])
        class_cell = ws.cell(row=row, column=col_idx["Classificação"])
        if status_cell.value == "OK":
            status_cell.fill = green_fill
        elif status_cell.value == "Divergente":
            status_cell.fill = red_fill
        else:
            status_cell.fill = yellow_fill

        if class_cell.value == "Sem desvio":
            class_cell.fill = green_fill
        elif class_cell.value == "Leve":
            class_cell.fill = yellow_fill
        elif class_cell.value == "Moderada":
            class_cell.fill = orange_fill
        elif class_cell.value == "Crítica":
            class_cell.fill = red_fill

    for col, width in {
        "A": 10, "B": 16, "C": 18, "D": 38, "E": 24, "F": 20,
        "G": 24, "H": 18, "I": 14, "J": 14, "K": 14, "L": 16
    }.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws_div = wb.create_sheet("Divergências")
    ws_div.append(headers)
    for c in ws_div[1]:
        c.fill = dark_fill
        c.font = white_font
        c.alignment = Alignment(horizontal="center")
        c.border = border_bottom

    divergentes = [r for r in dados if r["Status"] == "Divergente"]
    divergentes = sorted(divergentes, key=lambda x: abs(x["Diferença"] or 0), reverse=True)
    for row in divergentes:
        ws_div.append([row.get(h) for h in headers])

    for row in range(2, ws_div.max_row + 1):
        for col in [5, 6, 7, 8, 9, 10]:
            ws_div.cell(row=row, column=col).number_format = '#,##0.00'

    for col, width in {
        "A": 10, "B": 16, "C": 18, "D": 38, "E": 24, "F": 20,
        "G": 24, "H": 18, "I": 14, "J": 14, "K": 14, "L": 16
    }.items():
        ws_div.column_dimensions[col].width = width

    ws_top = wb.create_sheet("Top Divergências")
    top_headers = ["Ranking", "Matrícula", "CPF", "Nome do colaborador", "Diferença", "Classificação"]
    ws_top.append(top_headers)
    for c in ws_top[1]:
        c.fill = teal_fill
        c.font = white_font
        c.alignment = Alignment(horizontal="center")

    for idx, row in enumerate(divergentes[:10], start=1):
        ws_top.append([idx, row["Matrícula"], row["CPF"], row["Nome do colaborador"], row["Diferença"], row["Classificação"]])

    for row in range(2, ws_top.max_row + 1):
        ws_top.cell(row=row, column=5).number_format = '#,##0.00'

    ws_dash = wb.create_sheet("Dashboard")
    wb._sheets.remove(ws_dash)
    wb._sheets.insert(0, ws_dash)

    total = len(dados)
    ok_count = sum(1 for r in dados if r["Status"] == "OK")
    div_count = sum(1 for r in dados if r["Status"] == "Divergente")
    sum_diff_abs = sum(abs(r["Diferença"] or 0) for r in dados if r["Diferença"] is not None)
    ticket_medio = sum_diff_abs / div_count if div_count else 0
    light_count = sum(1 for r in dados if r["Classificação"] == "Leve")
    moderate_count = sum(1 for r in dados if r["Classificação"] == "Moderada")
    critical_count = sum(1 for r in dados if r["Classificação"] == "Crítica")
    sem_dados = sum(1 for r in dados if r["Status"] not in ["OK", "Divergente"])

    ws_dash["A1"] = "Dashboard de Auditoria de Benefícios"
    ws_dash["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws_dash["A1"].fill = dark_fill
    ws_dash["A1"].alignment = Alignment(horizontal="center")
    ws_dash.merge_cells("A1:D1")

    kpis = [
        ("Total de colaboradores", total),
        ("Colaboradores OK", ok_count),
        ("Colaboradores divergentes", div_count),
        ("% de divergência", div_count / total if total else 0),
        ("Valor total das diferenças", sum_diff_abs),
        ("Ticket médio da divergência", ticket_medio),
    ]
    positions = [("A3", "B3"), ("C3", "D3"), ("A6", "B6"), ("C6", "D6"), ("A9", "B9"), ("C9", "D9")]
    fills = [blue_fill, green_fill, red_fill, yellow_fill, blue_fill, green_fill]

    for (label, value), (a, b), fill in zip(kpis, positions, fills):
        ws_dash[a] = label
        ws_dash[a].font = bold_font
        ws_dash[a].fill = fill
        ws_dash[a].alignment = Alignment(horizontal="center")
        ws_dash[b] = value
        ws_dash[b].fill = fill
        ws_dash[b].alignment = Alignment(horizontal="center")
        if "%" in label:
            ws_dash[b].number_format = "0.0%"
        else:
            ws_dash[b].number_format = '#,##0.00'

    ws_dash["F2"] = "Distribuição por classificação"
    ws_dash["F3"] = "Leve"; ws_dash["G3"] = light_count
    ws_dash["F4"] = "Moderada"; ws_dash["G4"] = moderate_count
    ws_dash["F5"] = "Crítica"; ws_dash["G5"] = critical_count

    ws_dash["F8"] = "Status"; ws_dash["G8"] = "Quantidade"
    ws_dash["F9"] = "OK"; ws_dash["G9"] = ok_count
    ws_dash["F10"] = "Divergente"; ws_dash["G10"] = div_count
    ws_dash["F11"] = "Sem dados"; ws_dash["G11"] = sem_dados
    for cell in ["F8", "G8"]:
        ws_dash[cell].font = white_font
        ws_dash[cell].fill = teal_fill

    bar = BarChart()
    bar.title = "Colaboradores por status"
    data = Reference(ws_dash, min_col=7, min_row=8, max_row=11)
    cats = Reference(ws_dash, min_col=6, min_row=9, max_row=11)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.height = 7
    bar.width = 12
    ws_dash.add_chart(bar, "A13")

    pie = PieChart()
    pie.title = "Classificação das divergências"
    data2 = Reference(ws_dash, min_col=7, min_row=3, max_row=5)
    cats2 = Reference(ws_dash, min_col=6, min_row=3, max_row=5)
    pie.add_data(data2, titles_from_data=False)
    pie.set_categories(cats2)
    pie.height = 7
    pie.width = 10
    ws_dash.add_chart(pie, "N13")

    ws_dash["J2"] = "Top 5 maiores divergências"
    for idx, h in enumerate(["Nome", "Diferença", "Classificação"], start=10):
        c = ws_dash.cell(row=3, column=idx, value=h)
        c.fill = teal_fill
        c.font = white_font

    for i, row in enumerate(divergentes[:5], start=4):
        ws_dash[f"J{i}"] = row["Nome do colaborador"]
        ws_dash[f"K{i}"] = row["Diferença"]
        ws_dash[f"L{i}"] = row["Classificação"]
        ws_dash[f"K{i}"].number_format = '#,##0.00'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()

st.title("📊 Auditoria de Benefícios Online")
st.caption("Envie o PDF e baixe o Excel no mesmo formato do relatório aprovado.")

with st.sidebar:
    st.header("Regra da análise")
    st.write("Comparação simples:")
    st.write("- Assistência médica SulAmérica T")
    st.write("- Copartic SulAmérica")
    st.write("- Assist odonto SulAmérica T")
    st.write("- versus Titular")

arquivo = st.file_uploader("Selecione o PDF", type=["pdf"])

if arquivo:
    with st.spinner("Processando arquivo..."):
        dados = extrair_dados_pdf(arquivo.read())

    total = len(dados)
    divergentes = sum(1 for r in dados if r["Status"] == "Divergente")
    ok = sum(1 for r in dados if r["Status"] == "OK")

    c1, c2, c3 = st.columns(3)
    c1.metric("Total", total)
    c2.metric("OK", ok)
    c3.metric("Divergentes", divergentes)

    st.subheader("Prévia")
    st.dataframe(dados[:50], use_container_width=True)

    excel_bytes = gerar_excel_nivel2(dados)
    st.download_button(
        "Baixar relatório Excel",
        data=excel_bytes,
        file_name=f"auditoria_beneficios_{Path(arquivo.name).stem}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
else:
    st.info("Envie um PDF para começar.")
