import os
import io
import subprocess
import tempfile
import pandas as pd
import streamlit as st
from datetime import datetime, timedelta, timezone
from docx import Document

# ==============================================
# CONFIGURAÇÃO DA PÁGINA
# ==============================================
st.set_page_config(page_title="Gerador de Memorandos", page_icon="🏥", layout="wide")

st.markdown("""
<div style="display: flex; align-items: center; gap: 15px; margin-bottom: 20px;">
    <span style="font-size: 40px;">🏥</span>
    <div>
        <h1 style="margin: 0; font-size: 24px;">Emissor de Memorandos Individuais</h1>
        <p style="margin: 0; color: #666;">Hospital Dr. Jackson Lago — Núcleo de Segurança do Paciente</p>
    </div>
</div>
""", unsafe_allow_html=True)

# ==============================================
# FUNÇÕES UTILITÁRIAS
# ==============================================
def formatar_data_br(valor):
    try:
        if pd.isna(valor) or str(valor).strip() == "" or str(valor).strip().lower() == "nan":
            return ""
        return pd.to_datetime(valor).strftime("%d/%m/%Y")
    except Exception:
        return str(valor).strip()

def limpar_numero_float(valor):
    if pd.isna(valor) or str(valor).strip().lower() == "nan":
        return ""
    try:
        if isinstance(valor, float) and valor.is_integer():
            return str(int(valor))
        v_str = str(valor).strip()
        if v_str.endswith(".0"):
            return v_str[:-2]
        return v_str
    except Exception:
        return str(valor)

def tratar_str_limpa(valor):
    if pd.isna(valor) or str(valor).strip().lower() in ("nan", "none", ""):
        return ""
    return str(valor).strip()

def obter_data_por_extenso(dt):
    meses = {
        1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
        5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
        9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"
    }
    return f"{dt.day} de {meses[dt.month]} de {dt.year}"

def substituir_texto_protegendo_logos(doc, dicionario_tags):
    titulos_negrito = (
        "MEMO:", "DE:", "PARA:", "ASSUNTO:",
        "DATA DA OCORRÊNCIA:", "DATA DA NOTIFICAÇÃO:",
        "TURNO QUE OCORREU INCIDENTE:", "ONDE OCORREU INCIDENTE:",
        "TIPO DE INCIDENTE:", "CLASSIFICAÇÃO DO INCIDENTE:",
        "DESCRIÇÃO DA NOTIFICAÇÃO:", "PACIENTE:", "LEITO:",
        "SETOR NOTIFICANTE:", "SUGESTÃO:"
    )
    def processar_paragrafo(paragrafo):
        texto_atual = paragrafo.text
        if not any(tag in texto_atual for tag in dicionario_tags):
            return
        nome_fonte, tamanho_fonte = None, None
        for r in paragrafo.runs:
            if r.font.name: nome_fonte = r.font.name
            if r.font.size: tamanho_fonte = r.font.size
            if nome_fonte and tamanho_fonte: break
        for tag, valor in dicionario_tags.items():
            if tag in texto_atual:
                texto_atual = texto_atual.replace(tag, str(valor))
        for run in paragrafo.runs:
            if not run._element.xpath('.//w:drawing | .//w:pict'):
                run.text = ""
        def aplicar_estilo(run, negrito):
            run.bold = negrito
            if nome_fonte: run.font.name = nome_fonte
            if tamanho_fonte: run.font.size = tamanho_fonte
        texto_limpo = texto_atual.lstrip("• \t")
        if ":" in texto_atual and any(texto_limpo.startswith(t) for t in titulos_negrito):
            idx = texto_atual.index(":")
            run_titulo = paragrafo.add_run(texto_atual[:idx+1])
            aplicar_estilo(run_titulo, True)
            run_valor = paragrafo.add_run(texto_atual[idx+1:])
            aplicar_estilo(run_valor, False)
        else:
            run_geral = paragrafo.add_run(texto_atual)
            aplicar_estilo(run_geral, False)
    for paragrafo in doc.paragraphs:
        processar_paragrafo(paragrafo)
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    processar_paragrafo(paragrafo)

def converter_docx_para_pdf_bytes(docx_bytes):
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            caminho_docx = os.path.join(tmpdir, "temp.docx")
            caminho_pdf = os.path.join(tmpdir, "temp.pdf")
            with open(caminho_docx, "wb") as f:
                f.write(docx_bytes)
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "pdf", caminho_docx, "--outdir", tmpdir],
                check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE
            )
            if os.path.exists(caminho_pdf):
                with open(caminho_pdf, "rb") as f:
                    return f.read()
    except Exception:
        return None
    return None
# ==============================================
# MAPEAMENTO DE COLUNAS
# ==============================================
MEMO_COLUNAS = [
    {"status": 1, "memo": 15, "resposta": 16, "email": 17, "gestor": 13, "setor": 14},
    {"status": 1, "memo": 20, "resposta": 21, "email": 22, "gestor": 18, "setor": 19},
    {"status": 1, "memo": 25, "resposta": 26, "email": 27, "gestor": 23, "setor": 24},
    {"status": 1, "memo": 30, "resposta": 31, "email": 32, "gestor": 28, "setor": 29},
    {"status": 1, "memo": 35, "resposta": 36, "email": 37, "gestor": 33, "setor": 34},
]

# ==============================================
# PROCESSAMENTO DE DADOS
# ==============================================
def interpretar_status(texto_status):
    s = str(texto_status).strip().upper()
    if "ENVIAD" in s and "NÃO" not in s and "NAO" not in s:
        return "ENVIADO"
    elif "TRATATIVA" in s:
        return "TRATATIVA"
    elif "RETIFICAR" in s:
        return "RETIFICAR"
    elif "NÃO ENVIAR" in s or "NAO ENVIAR" in s:
        return "NAO_ENVIAR"
    elif "ANALIS" in s or "ANÁLIS" in s:
        return "ANALISE"
    else:
        return "PENDENTE"

def extrair_memorandos_da_linha(linha, num_colunas):
    lista_memos = []
    for g in MEMO_COLUNAS:
        if num_colunas <= g["memo"]:
            continue
        num_memo = limpar_numero_float(linha.iat[g["memo"]])
        if not num_memo or "Nº MEMO" in num_memo.upper() or num_memo in ("0", "0.0", "-"):
            continue
        status_bruto = linha.iat[g["status"]] if num_colunas > g["status"] else ""
        lista_memos.append({
            "numero_memo": num_memo,
            "status_memo": interpretar_status(status_bruto),
            "resposta": tratar_str_limpa(linha.iat[g["resposta"]]) if num_colunas > g["resposta"] else "",
            "email": tratar_str_limpa(linha.iat[g["email"]]) if num_colunas > g["email"] else "",
            "gestor": tratar_str_limpa(linha.iat[g["gestor"]]) if num_colunas > g["gestor"] else "",
            "setor_notificado": tratar_str_limpa(linha.iat[g["setor"]]) if num_colunas > g["setor"] else "",
        })
    return lista_memos

def extrair_valor_numerico_notif(num_notif_str):
    digitos = "".join(ch for ch in str(num_notif_str) if ch.isdigit())
    return int(digitos) if digitos else -1

def processar_linha(index, linha, num_colunas, data_extenso_envio):
    def pegar_col(pos, padrao=""):
        return linha.iat[pos] if num_colunas > pos else padrao
    num_notif_bruto = limpar_numero_float(pegar_col(0, ""))
    if num_notif_bruto.upper() in ("STATUS", "Nº", "N°", "0", "") or "NOTIF" in num_notif_bruto.upper():
        return None, [], 0
    nome_do_paciente = tratar_str_limpa(pegar_col(9, ""))
    if nome_do_paciente.upper() in ("PACIENTE", "", "0"):
        return None, [], 0
    lista_memos = extrair_memorandos_da_linha(linha, num_colunas)
    if not lista_memos:
        return None, [], 0
    dados = {
        "index": index,
        "num_notif": num_notif_bruto,
        "ordem_num": extrair_valor_numerico_notif(num_notif_bruto),
        "data_extenso_envio": data_extenso_envio,
        "dt_ocorr": formatar_data_br(pegar_col(2, "")),
        "dt_notif": formatar_data_br(pegar_col(3, "")),
        "onde_ocorreu": tratar_str_limpa(pegar_col(5, "Não informado")),
        "tipo_incidente": tratar_str_limpa(pegar_col(6, "")),
        "classificacao_incidente": tratar_str_limpa(pegar_col(7, "")),
        "descricao_notificacao": tratar_str_limpa(pegar_col(8, "")),
        "nome_do_paciente": nome_do_paciente,
        "leito_paciente": limpar_numero_float(pegar_col(10, "")),
        "setor_notificante_bruto": tratar_str_limpa(pegar_col(11, "")),
        "sugestao_nsp": tratar_str_limpa(pegar_col(12, "")),
        "turno_planilha": str(pegar_col(4, "")).strip().upper(),
        "lista_memos": lista_memos,
    }
    return dados, lista_memos, len(lista_memos)
# ==============================================
# CARREGAMENTO E EXECUÇÃO PRINCIPAL
# ==============================================
@st.cache_data
def carregar_planilha(arquivo):
    if arquivo.name.endswith(".csv"):
        return pd.read_csv(arquivo)
    return pd.read_excel(arquivo)

arquivo_planilha = st.file_uploader(
    "📂 Carregue a planilha de notificações (.xlsx ou .csv)",
    type=["xlsx", "csv"]
)

if arquivo_planilha is not None:
    df = carregar_planilha(arquivo_planilha)
    fuso_brasilia = timezone(timedelta(hours=-3))
    data_extenso_envio = obter_data_por_extenso(datetime.now(fuso_brasilia))
    num_colunas = len(df.columns)

    registros_validos = []
    qtd_pendentes = 0
    qtd_analise = 0
    qtd_enviados = 0
    qtd_tratativa = 0
    qtd_retificar = 0
    qtd_nao_enviar = 0

    for index, linha in df.iterrows():
        dados, lista_memos, qtd = processar_linha(index, linha, num_colunas, data_extenso_envio)
        if dados:
            registros_validos.append(dados)
            for memo in lista_memos:
                status = memo["status_memo"]
                if status == "PENDENTE":
                    qtd_pendentes += 1
                elif status == "ANALISE":
                    qtd_analise += 1
                elif status == "ENVIADO":
                    qtd_enviados += 1
                elif status == "TRATATIVA":
                    qtd_tratativa += 1
                elif status == "RETIFICAR":
                    qtd_retificar += 1
                elif status == "NAO_ENVIAR":
                    qtd_nao_enviar += 1

    registros_validos.sort(key=lambda x: x["ordem_num"])

    st.subheader("📊 Resumo da Carga")
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    col1.metric("🔵 Pendentes", qtd_pendentes)
    col2.metric("🟡 Em Análise", qtd_analise)
    col3.metric("🟢 Enviados", qtd_enviados)
    col4.metric("🟠 Em Tratativa", qtd_tratativa)
    col5.metric("🔴 Retificar", qtd_retificar)
    col6.metric("⚫ Não Enviar", qtd_nao_enviar)

    total_memos = qtd_pendentes + qtd_analise + qtd_enviados + qtd_tratativa + qtd_retificar + qtd_nao_enviar
    st.info(f"✅ {len(registros_validos)} notificações processadas → {total_memos} memorandos identificados")
    st.markdown("---")

    st.subheader("📋 Memorandos Disponíveis")
    if not registros_validos:
        st.warning("Nenhum registro válido encontrado. Verifique a ordem das colunas da planilha.")
    else:
        for dados in registros_validos:
            for idx, memo in enumerate(dados["lista_memos"]):
                renderizar_memorando(dados, memo, idx)
else:
    st.info("👆 Por favor, carregue uma planilha (.xlsx ou .csv) para começar.")
