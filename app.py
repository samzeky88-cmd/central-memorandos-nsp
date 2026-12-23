import os
import io
import subprocess
import tempfile
import pandas as pd
import streamlit as st
from datetime import datetime, timedelta, timezone
from docx import Document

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

        nome_fonte = None
        tamanho_fonte = None
        for r in paragrafo.runs:
            if r.font.name:
                nome_fonte = r.font.name
            if r.font.size:
                tamanho_fonte = r.font.size
            if nome_fonte and tamanho_fonte:
                break

        for tag, valor in dicionario_tags.items():
            if tag in texto_atual:
                texto_atual = texto_atual.replace(tag, str(valor))

        for run in paragrafo.runs:
            if not run._element.xpath('.//w:drawing | .//w:pict'):
                run.text = ""

        def aplicar_estilo(run, negrito):
            run.bold = negrito
            if nome_fonte:
                run.font.name = nome_fonte
            if tamanho_fonte:
                run.font.size = tamanho_fonte

        texto_limpo = texto_atual.lstrip("• \t")
        if ":" in texto_atual and any(texto_limpo.startswith(t) for t in titulos_negrito):
            indice_dois_pontos = texto_atual.index(":")
            parte_titulo = texto_atual[:indice_dois_pontos + 1]
            parte_valor = texto_atual[indice_dois_pontos + 1:]

            run_titulo = paragrafo.add_run(parte_titulo)
            aplicar_estilo(run_titulo, True)

            run_valor = paragrafo.add_run(parte_valor)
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
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE
            )
            if os.path.exists(caminho_pdf):
                with open(caminho_pdf, "rb") as f:
                    return f.read()
    except Exception:
        return None
    return None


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


def extrair_memorandos_da_linha(linha, num_colunas):
    lista_memos = []
    campos = [
        (15, 16, 17, 13, 14),
        (20, 21, 22, 18, 19),
        (25, 26, 27, 23, 24),
        (30, 31, 32, 28, 29),
        (35, 36, 37, 33, 34),
    ]
    for idx_memo, idx_resp, idx_email, idx_gestor, idx_setor in campos:
        if num_colunas > idx_memo:
            num_memo = limpar_numero_float(linha.iat[idx_memo])
            if num_memo and "N° MEMO" not in num_memo.upper() and "Nº MEMO" not in num_memo.upper() and num_memo not in ("", "0", "0.0", "-"):
                resposta = tratar_str_limpa(linha.iat[idx_resp]) if num_colunas > idx_resp else ""
                email = tratar_str_limpa(linha.iat[idx_email]) if num_colunas > idx_email else ""
                gestor = tratar_str_limpa(linha.iat[idx_gestor]) if num_colunas > idx_gestor else ""
                setor_notif = tratar_str_limpa(linha.iat[idx_setor]) if num_colunas > idx_setor else ""

                lista_memos.append({
                    "numero_memo": num_memo,
                    "resposta": resposta,
                    "email": email,
                    "gestor": gestor,
                    "setor_notificado": setor_notif
                })
    return lista_memos


def extrair_valor_numerico_notif(num_notif_str):
    digitos = "".join(ch for ch in str(num_notif_str) if ch.isdigit())
    return int(digitos) if digitos else -1


def processar_linha(index, linha, num_colunas, data_extenso_envio):
    def pegar_col(pos, padrao=""):
        return linha.iat[pos] if num_colunas > pos else padrao

    num_notif_bruto = limpar_numero_float(pegar_col(0, ""))
    status_bruto = tratar_str_limpa(pegar_col(1, "")).upper()
    nome_do_paciente = tratar_str_limpa(pegar_col(9, ""))

    if num_notif_bruto.upper() in ("STATUS", "NO", "N°", "Nº") or "NOTIF" in num_notif_bruto.upper():
        return None, None, 0
    if nome_do_paciente.upper() == "PACIENTE":
        return None, None, 0

    lista_memos = extrair_memorandos_da_linha(linha, num_colunas)

    if nome_do_paciente in ("", "0") and status_bruto == "" and not lista_memos:
        return None, None, 0

    num_notif = num_notif_bruto if num_notif_bruto not in ("", "0") else f"Linha {index + 2}"
    if nome_do_paciente in ("", "0"):
        nome_do_paciente = "(Paciente não informado)"

    if "ENVIAD" in status_bruto and "NÃO" not in status_bruto and "NAO" not in status_bruto:
        status_envio = "ENVIADO"
    elif "TRATATIVA" in status_bruto:
        status_envio = "TRATATIVA"
    elif "RETIFICAR" in status_bruto:
        status_envio = "RETIFICAR"
    elif "NÃO ENVIAR" in status_bruto or "NAO ENVIAR" in status_bruto or status_bruto in ("NÃO", "NAO"):
        status_envio = "NAO_ENVIAR"
    elif "ANALIS" in status_bruto or "ANÁLIS" in status_bruto:
        status_envio = "ANALISE"
    else:
        status_envio = "PENDENTE"

    dt_ocorr = formatar_data_br(pegar_col(2, ""))
    dt_notif = formatar_data_br(pegar_col(3, ""))
    turno_planilha = str(pegar_col(4, "")).strip().upper()
    onde_ocorreu = tratar_str_limpa(pegar_col(5, "Não informado"))
    tipo_incidente = tratar_str_limpa(pegar_col(6, ""))
    classificacao_incidente = tratar_str_limpa(pegar_col(7, ""))
    descricao_notificacao = tratar_str_limpa(pegar_col(8, ""))
    leito_paciente = limpar_numero_float(pegar_col(10, ""))
    setor_notificante_bruto = tratar_str_limpa(pegar_col(11, ""))
    sugestao_nsp = tratar_str_limpa(pegar_col(12, ""))

    if not lista_memos:
        gestor_1 = tratar_str_limpa(pegar_col(13, ""))
        setor_1 = tratar_str_limpa(pegar_col(14, ""))
        email_1 = tratar_str_limpa(pegar_col(17, ""))
        lista_memos = [{
            "numero_memo": "SEM_MEMO",
            "resposta": "",
            "email": email_1,
            "gestor": gestor_1,
            "setor_notificado": setor_1
        }]
        qtd_memos_reais = 0
    else:
        qtd_memos_reais = len(lista_memos)

    dados_linha = {
        "index": index,
        "linha": linha,
        "num_notif": num_notif,
        "ordem_num": extrair_valor_numerico_notif(num_notif_bruto),
        "data_extenso_envio": data_extenso_envio,
        "dt_ocorr": dt_ocorr,
        "dt_notif": dt_notif,
        "onde_ocorreu": onde_ocorreu,
        "tipo_incidente": tipo_incidente,
        "classificacao_incidente": classificacao_incidente,
        "descricao_notificacao": descricao_notificacao,
        "nome_do_paciente": nome_do_paciente,
        "leito_paciente": leito_paciente,
        "setor_notificante_bruto": setor_notificante_bruto,
        "sugestao_nsp": sugestao_nsp,
        "turno_planilha": turno_planilha,
        "status_envio": status_envio,
        "lista_memos": lista_memos,
        "qtd_memos_reais": qtd_memos_reais
    }

    return status_envio, dados_linha, qtd_memos_reais


def renderizar_memorando(
    index, memo_idx, memo, linha, num_notif, data_extenso_envio, dt_ocorr, dt_notif,
    onde_ocorreu, tipo_incidente, classificacao_incidente, descricao_notificacao,
    nome_do_paciente, leito_paciente, setor_notificante_bruto, sugestao_nsp,
    turno_planilha, status_envio
