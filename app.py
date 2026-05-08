
import io
import re
from pathlib import Path

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, PieChart, Reference

st.set_page_config(page_title="Auditoria de Benefícios Online", page_icon="📊", layout="wide")

def br_to_float(valor: str) -> float:
    return float(valor.replace(".", "").replace(",", "."))

def valor(regex, text):
    m = regex.search(text)
    return br_to_float(m.group(1)) if m else 0.0

def dependentes_do_texto(text):
    padrao = re.compile(r"(\d{3}\.\d{3}\.\d{3}-\d{2})\s+(.+?)\s+Nasc:\s+(\d{2}/\d{2}/\d{4})\s+([\d\.,]+)")
    deps = []
    for m in padrao.finditer(text):
        deps.append({
            "CPF dependente": m.group(1).strip(),
            "Nome dependente": m.group(2).strip(),
            "Nascimento": m.group(3).strip(),
            "Valor informado dependente": br_to_float(m.group(4)),
        })
    return deps

def classificar(diff, status):
    if status != "Divergente":
        return "Sem desvio"
    if abs(diff) <= 50:
        return "Leve"
    if abs(diff) <= 200:
        return "Moderada"
    return "Crítica"

def extrair_dados_pdf(pdf_bytes):
    reg_nome = re.compile(r"Beneficiário:\s*(.+)")
    reg_cpf = re.compile(r"CPF:\s*(\d{3}\.\d{3}\.\d{3}-\d{2})")
    reg_matricula = re.compile(r"Cadastro:\s*(\d+)")

    reg_med_t = re.compile(r"ASSIT MEDICA SULAMERICA T\s+([\d\.,]+)")
    reg_cop = re.compile(r"COPARTIC SULAMERICA\s+([\d\.,]+)")
    reg_odon_t_sub = re.compile(r"ASS ODONTO T MES SUBSEQ\s+([\d\.,]+)")
    reg_odon_t = re.compile(r"ASSIT ODONTO SULAMERICA T\s+([\d\.,]+)")
    reg_titular = re.compile(r"Titular\s+([\d\.,]+)")

    reg_med_d = re.compile(r"ASSIT MEDICA SULAMERICA D\s+([\d\.,]+)")
    reg_odon_d_sub = re.compile(r"ASS ODONTO D MES SUBSEQ\s+([\d\.,]+)")
    reg_odon_d = re.compile(r"ASSIT ODONTO SULAMERICA D\s+([\d\.,]+)")

    titular, dependentes, resumo_dep = [], [], []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pagina, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            if not text.strip():
                continue

            nome = reg_nome.search(text).group(1).strip() if reg_nome.search(text) else ""
            cpf = reg_cpf.search(text).group(1).strip() if reg_cpf.search(text) else ""
            matricula = reg_matricula.search(text).group(1).strip() if reg_matricula.search(text) else ""

            med_t = valor(reg_med_t, text)
            cop = valor(reg_cop, text)
            odon_t_sub = valor(reg_odon_t_sub, text)
            odon_t = valor(reg_odon_t, text)
            total_titular = med_t + cop + odon_t_sub + odon_t

            m_tit = reg_titular.search(text)
            vlr_titular = br_to_float(m_tit.group(1)) if m_tit else None

            if vlr_titular is None:
                diff_t = None
                status_t = "Sem titular"
            else:
                diff_t = round(total_titular - vlr_titular, 2)
                status_t = "OK" if abs(diff_t) < 0.01 else "Divergente"

            titular.append({
                "Página": pagina,
                "Matrícula": matricula,
                "CPF": cpf,
                "Nome do colaborador": nome,
                "Assistência médica SulAmérica T": med_t,
                "Copartic SulAmérica": cop,
                "Odonto T mês subseq.": odon_t_sub,
                "Assist odonto SulAmérica T": odon_t,
                "Total eventos titular": total_titular,
                "Titular": vlr_titular,
                "Diferença titular": diff_t,
                "Status titular": status_t,
                "Classificação titular": classificar(diff_t or 0, status_t),
            })

            med_d = valor(reg_med_d, text)
            odon_d_sub = valor(reg_odon_d_sub, text)
            odon_d = valor(reg_odon_d, text)
            total_d_eventos = med_d + odon_d_sub + odon_d

            deps = dependentes_do_texto(text)
            total_d_informado = sum(d["Valor informado dependente"] for d in deps)
            if deps or total_d_eventos:
                diff_d = round(total_d_eventos - total_d_informado, 2)
                status_d = "OK" if abs(diff_d) < 0.01 else "Divergente"
            else:
                diff_d = None
                status_d = "Sem dependentes"

            resumo_dep.append({
                "Página": pagina,
                "Matrícula": matricula,
                "CPF titular": cpf,
                "Nome do titular": nome,
                "Assistência médica SulAmérica D": med_d,
                "Odonto D mês subseq.": odon_d_sub,
                "Assist odonto SulAmérica D": odon_d,
                "Total eventos dependentes": total_d_eventos,
                "Total informado dependentes": total_d_informado,
                "Diferença dependentes": diff_d,
                "Status dependentes": status_d,
                "Qtd dependentes": len(deps),
            })

            for dep in deps:
                dependentes.append({
                    "Página": pagina,
                    "Matrícula titular": matricula,
                    "CPF titular": cpf,
                    "Nome do titular": nome,
                    "CPF dependente": dep["CPF dependente"],
                    "Nome dependente": dep["Nome dependente"],
                    "Nascimento": dep["Nascimento"],
                    "Valor informado dependente": dep["Valor informado dependente"],
                    "Total eventos dependentes do titular": total_d_eventos,
                    "Total informado dependentes do titular": total_d_informado,
                    "Diferença total dependentes": diff_d,
                    "Status dependentes": status_d,
                })

    return titular, dependentes, resumo_dep

def style_header(ws, fill):
    font = Font(color="FFFFFF", bold=True)
    border = Border(bottom=Side(style="thin", color="D9D9D9"))
    for c in ws[1]:
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center")
        c.border = border

def add_sheet(wb, name, rows, fill_color="1F4E78"):
    ws = wb.create_sheet(name)
    headers = list(rows[0].keys()) if rows else []
    if headers:
        ws.append(headers)
        for r in rows:
            ws.append([r.get(h) for h in headers])
        style_header(ws, PatternFill("solid", fgColor=fill_color))
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[chr(64+col) if col <= 26 else "A"].width = 18
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = '#,##0.00'
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    return ws

def gerar_excel(titular, dependentes, resumo_dep):
    wb = Workbook()
    wb.remove(wb.active)

    dark = "1F4E78"
    teal = "0F766E"
    green = PatternFill("solid", fgColor="C6E0B4")
    red = PatternFill("solid", fgColor="F4CCCC")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    blue = PatternFill("solid", fgColor="DDEBF7")
    white_font = Font(color="FFFFFF", bold=True)
    bold = Font(bold=True)

    ws_t = add_sheet(wb, "Análise Titular", titular, dark)
    ws_div_t = add_sheet(wb, "Divergências Titular", sorted([r for r in titular if r["Status titular"]=="Divergente"], key=lambda x: abs(x["Diferença titular"] or 0), reverse=True), dark)
    ws_dep = add_sheet(wb, "Dependentes", dependentes, teal)
    ws_res = add_sheet(wb, "Resumo Dependentes", resumo_dep, teal)

    top = []
    for r in titular:
        if r["Status titular"] == "Divergente":
            top.append({"Tipo":"Titular","Matrícula":r["Matrícula"],"CPF":r["CPF"],"Nome":r["Nome do colaborador"],"Diferença":r["Diferença titular"],"Status":r["Classificação titular"]})
    for r in resumo_dep:
        if r["Status dependentes"] == "Divergente":
            top.append({"Tipo":"Dependentes","Matrícula":r["Matrícula"],"CPF":r["CPF titular"],"Nome":r["Nome do titular"],"Diferença":r["Diferença dependentes"],"Status":r["Status dependentes"]})
    top = sorted(top, key=lambda x: abs(x["Diferença"] or 0), reverse=True)[:10]
    for i, r in enumerate(top, start=1):
        r["Ranking"] = i
    top = [{"Ranking":r["Ranking"], **{k:v for k,v in r.items() if k!="Ranking"}} for r in top]
    add_sheet(wb, "Top Divergências", top, teal)

    ws = wb.create_sheet("Dashboard", 0)
    ws["A1"] = "Dashboard de Auditoria de Benefícios"
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    ws["A1"].fill = PatternFill("solid", fgColor=dark)
    ws.merge_cells("A1:D1")

    total = len(titular)
    ok_tit = sum(1 for r in titular if r["Status titular"]=="OK")
    div_tit = sum(1 for r in titular if r["Status titular"]=="Divergente")
    ok_dep = sum(1 for r in resumo_dep if r["Status dependentes"]=="OK")
    div_dep = sum(1 for r in resumo_dep if r["Status dependentes"]=="Divergente")
    qtd_dep = sum(r["Qtd dependentes"] for r in resumo_dep)
    dif_tit = sum(abs(r["Diferença titular"] or 0) for r in titular)
    dif_dep = sum(abs(r["Diferença dependentes"] or 0) for r in resumo_dep if r["Diferença dependentes"] is not None)

    kpis = [
        ("Total colaboradores", total, blue), ("Titulares OK", ok_tit, green),
        ("Titulares divergentes", div_tit, red), ("Dependentes cadastrados", qtd_dep, blue),
        ("Dependentes OK", ok_dep, green), ("Dependentes divergentes", div_dep, red),
        ("Diferença total titular", dif_tit, yellow), ("Diferença total dependentes", dif_dep, yellow),
    ]
    positions = ["A3","C3","A6","C6","A9","C9","A12","C12"]
    for (label, val, fill), pos in zip(kpis, positions):
        ws[pos] = label
        ws[pos].font = bold
        ws[pos].fill = fill
        value_cell = ws.cell(row=ws[pos].row, column=ws[pos].column+1)
        value_cell.value = val
        value_cell.fill = fill
        if isinstance(val, float):
            value_cell.number_format = '#,##0.00'

    ws["F2"], ws["G2"] = "Status Titular", "Quantidade"
    ws["F3"], ws["G3"] = "OK", ok_tit
    ws["F4"], ws["G4"] = "Divergente", div_tit
    ws["F5"], ws["G5"] = "Sem titular", total-ok_tit-div_tit
    ws["J2"], ws["K2"] = "Status Dependentes", "Quantidade"
    ws["J3"], ws["K3"] = "OK", ok_dep
    ws["J4"], ws["K4"] = "Divergente", div_dep

    for cell in ["F2","G2","J2","K2"]:
        ws[cell].fill = PatternFill("solid", fgColor=teal)
        ws[cell].font = white_font

    bar = BarChart()
    bar.title = "Status Titular"
    data = Reference(ws, min_col=7, min_row=2, max_row=5)
    cats = Reference(ws, min_col=6, min_row=3, max_row=5)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    ws.add_chart(bar, "A16")

    pie = PieChart()
    pie.title = "Status Dependentes"
    data2 = Reference(ws, min_col=11, min_row=2, max_row=4)
    cats2 = Reference(ws, min_col=10, min_row=3, max_row=4)
    pie.add_data(data2, titles_from_data=True)
    pie.set_categories(cats2)
    ws.add_chart(pie, "J16")

    for col in ["A","B","C","D","F","G","J","K"]:
        ws.column_dimensions[col].width = 24

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()

st.title("📊 Auditoria de Benefícios Online")
st.caption("Versão avançada: titular + odonto mês subsequente + dependentes.")

with st.sidebar:
    st.header("Regras atuais")
    st.write("Titular: Médica T + Copartic + Odonto T mês subseq. + Odonto T vs Titular.")
    st.write("Dependentes: Médica D + Odonto D mês subseq. + Odonto D vs soma das linhas de dependentes.")

arquivo = st.file_uploader("Selecione o PDF", type=["pdf"])

if arquivo is not None:
    if st.button("Processar arquivo", type="primary", use_container_width=True):
        with st.spinner("Processando arquivo..."):
            titular, dependentes, resumo = extrair_dados_pdf(arquivo.read())
            st.session_state["titular"] = titular
            st.session_state["dependentes"] = dependentes
            st.session_state["resumo"] = resumo
            st.session_state["df_titular"] = pd.DataFrame(titular)
            st.session_state["df_dependentes"] = pd.DataFrame(dependentes)

if "titular" in st.session_state:
    df_t = st.session_state["df_titular"]
    df_d = st.session_state["df_dependentes"]

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Colaboradores", len(df_t))
    c2.metric("Titulares OK", int((df_t["Status titular"]=="OK").sum()))
    c3.metric("Titulares divergentes", int((df_t["Status titular"]=="Divergente").sum()))
    c4.metric("Dependentes", len(df_d))

    st.subheader("Prévia - Titular")
    st.dataframe(df_t.head(50), use_container_width=True, hide_index=True)

    st.subheader("Prévia - Dependentes")
    if not df_d.empty:
        st.dataframe(df_d.head(50), use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum dependente identificado.")

    excel = gerar_excel(st.session_state["titular"], st.session_state["dependentes"], st.session_state["resumo"])
    st.download_button(
        "Baixar relatório Excel avançado",
        data=excel,
        file_name=f"auditoria_beneficios_avancada_{Path(arquivo.name).stem}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
else:
    st.info("Envie um PDF e clique em Processar arquivo.")
