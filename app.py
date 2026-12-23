import os
import io
import subprocess
import tempfile
import pandas as pd
import streamlit as st
from datetime import datetime, timedelta, timezone
from docx import Document

st.set_page_config(page_title="Gerador de Memorandos", page_icon="🏥", layout="wide")

if "enviados_sessao" not in st.session_state:
    st.session_state["enviados_sessao"] = set()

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
        (29, 30, 31, 27, 28),
        (34, 35, 36, 32, 33),
    ]
    for idx_memo, idx_resp, idx_email, idx_gestor, idx_setor in campos:
        if num_colunas > idx_memo:
            num_memo = limpar_numero_float(linha.iat[idx_memo])
            if (
                num_memo
                and "N° MEMO" not in num_memo.upper()
                and "Nº MEMO" not in num_memo.upper()
                and num_memo not in ("", "0", "0.0", "-")
            ):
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
    if status_bruto == "STATUS" or nome_do_paciente.upper() == "PACIENTE":
        return None, None, 0

    lista_memos = extrair_memorandos_da_linha(linha, num_colunas)

    if status_bruto == "" and not lista_memos:
        return None, None, 0

    num_notif = num_notif_bruto if num_notif_bruto not in ("", "0") else f"Linha {index + 2}"
    if nome_do_paciente in ("", "0"):
        nome_do_paciente = "(Paciente não informado)"

    status_escrito_na_planilha = (status_bruto != "")

    if "ENVIAD" in status_bruto and "NÃO" not in status_bruto and "NAO" not in status_bruto:
        status_envio = "ENVIADO"
    elif "TRATATIVA" in status_bruto:
        status_envio = "TRATATIVA"
    elif "RETIFICAR" in status_bruto:
        status_envio = "RETIFICAR"
    elif "NÃO ENVIAR" in status_bruto or "NAO ENVIAR" in status_bruto:
        status_envio = "NAO_ENVIAR"
    elif "ANALIS" in status_bruto or "ANÁLIS" in status_bruto:
        status_envio = "ANALISE"
    elif "PENDENTE" in status_bruto or (status_bruto == "" and len(lista_memos) > 0):
        status_envio = "PENDENTE"
    else:
        return None, None, 0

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
        "status_escrito_na_planilha": status_escrito_na_planilha,
        "lista_memos": lista_memos,
        "qtd_memos_reais": qtd_memos_reais
    }

    return status_envio, dados_linha, qtd_memos_reais
def renderizar_memorando(
    index, memo_idx, memo, linha, num_notif, data_extenso_envio, dt_ocorr, dt_notif,
    onde_ocorreu, tipo_incidente, classificacao_incidente, descricao_notificacao,
    nome_do_paciente, leito_paciente, setor_notificante_bruto, sugestao_nsp,
    turno_planilha, status_envio
):
    chave_item = f"{index}_{memo_idx}"
    marcado_sessao = chave_item in st.session_state["enviados_sessao"]
    status_efetivo = "ENVIADO" if (status_envio == "ENVIADO" or marcado_sessao) else status_envio

    num_memo_cru = memo["numero_memo"]
    sem_memorando = (num_memo_cru == "SEM_MEMO")
    texto_memo_exibicao = "Sem Memorando Preenchido" if sem_memorando else num_memo_cru

    email_destino = memo["email"]
    gestor_destinatario = memo["gestor"] or "GESTOR DE ENFERMAGEM"
    setor_notificado_final = memo["setor_notificado"] or onde_ocorreu

    badges = {
        "ENVIADO": "🟢 ENVIADO",
        "TRATATIVA": "🟡 EM TRATATIVA",
        "RETIFICAR": "🟠 RETIFICAR",
        "NAO_ENVIAR": "🔴 NÃO ENVIAR",
        "ANALISE": "⚪ EM ANÁLISE",
        "PENDENTE": "🔵 PENDENTE"
    }
    badge_status = badges.get(status_efetivo, "🔵 PENDENTE")

    st.markdown(
        f"**📄 Notificação: Nº {num_notif} | Memorando: {texto_memo_exibicao}** → "
        f"**{setor_notificado_final}** | *{gestor_destinatario}* — **{badge_status}**"
    )
    if email_destino:
        st.caption(f"✉️ E-mail: {email_destino}")

    col_nome, col_word, col_pdf, col_copiar = st.columns([1.5, 0.8, 0.8, 1.8])

    with col_nome:
        if status_efetivo == "ENVIADO":
            st.markdown(f"~~{nome_do_paciente}~~ 🟢 *(Já Enviado)*")
        elif status_efetivo == "TRATATIVA":
            st.markdown(f"**🟡 {nome_do_paciente}** *(Em Tratativa)*")
        elif status_efetivo == "RETIFICAR":
            st.markdown(f"**🟠 {nome_do_paciente}** *(Retificar)*")
        elif status_efetivo == "NAO_ENVIAR":
            st.markdown(f"~~{nome_do_paciente}~~ 🔴 *(Não Enviar)*")
        elif status_efetivo == "ANALISE":
            st.markdown(f"**⚪ {nome_do_paciente}** *(Em Análise)*")
        else:
            st.markdown(f"**🔵 {nome_do_paciente}** *(Pendente)*")

        if status_envio != "ENVIADO" and not sem_memorando:
            novo_check = st.checkbox(
                "Marcar como Enviado agora",
                value=marcado_sessao,
                key=f"chk_{chave_item}"
            )
            if novo_check != marcado_sessao:
                if novo_check:
                    st.session_state["enviados_sessao"].add(chave_item)
                else:
                    st.session_state["enviados_sessao"].discard(chave_item)
                st.rerun()

    if sem_memorando:
        with col_copiar:
            st.caption("⚠️ Aguardando número de memorando na planilha para gerar Word/PDF.")
        st.markdown("---")
        return

    num_memo_limpo = (
        num_memo_cru.replace("N°", "")
        .replace("Nº", "")
        .replace("No", "")
        .replace("NS", "")
        .replace("NSP", "")
        .replace("/", "-")
        .replace(" ", "")
        .strip()
    )
    nome_base_arquivo = f"NOTIF_N{num_notif}_MEMO_N{num_memo_limpo}"

    marca_manha = "X" if "MANH" in turno_planilha else ""
    marca_tarde = "X" if "TARD" in turno_planilha else ""
    marca_noite = "X" if "NOIT" in turno_planilha else ""

    if setor_notificante_bruto == "":
        setor_notificante_bruto = "NSP - NÚCLEO DE SEGURANÇA DO PACIENTE"

    dados_memorando = {
        "{{numero_memorando}}": num_memo_cru,
        "{{gestor}}": gestor_destinatario,
        "{{setor}}": setor_notificado_final,
        "{{notificacao_n}}": num_notif,
        "{{data_notificacao}}": dt_notif,
        "{{data_ocorrencia}}": dt_ocorr,
        "{{localizacao}}": onde_ocorreu,
        "{{tipo_incidente}}": tipo_incidente,
        "{{classificacao_incidente}}": classificacao_incidente,
        "{{descricao_notificacao}}": descricao_notificacao,
        "{{nome_paciente}}": nome_do_paciente,
        "{{leito}}": leito_paciente,
        "{{setor_notificante}}": setor_notificante_bruto,
        "{{sugestão}}": sugestao_nsp,
        "{{m}}": marca_manha,
        "{{t}}": marca_tarde,
        "{{n}}": marca_noite,
        "{{data_envio}}": data_extenso_envio
    }

    fuso_brasilia = timezone(timedelta(hours=-3))
    hora_atual = datetime.now(fuso_brasilia).hour
    if hora_atual < 12:
        saudacao = "Bom Dia Prezados"
    elif hora_atual < 18:
        saudacao = "Boa Tarde Prezados"
    else:
        saudacao = "Boa Noite Prezados"

    corpo_email = (
        f"{saudacao},\n\n"
        f"Segue em Anexo o Memorando {num_memo_cru} para ser analisado e respondido "
        f"(via e-mail) em até 15 dias após a data presente.\n\n"
        f"ATENÇÃO: A resposta via e-mail deve constar um arquivo em forma de word ou PDF para "
        f"arquivamento de respostas conforme rotina institucional. Não serão aceitas mensagens "
        f"via e-mail sem arquivo como resposta.\n\n"
        f"Segue abaixo a notificação para análise do incidente em equipe e resposta ao NSP:\n"
        f"• Memorando: {num_memo_cru}\n"
        f"• Notificação: Nº {num_notif}\n"
        f"• Destinatário: {gestor_destinatario} — {setor_notificado_final}\n\n"
        f"Atenciosamente,\n"
        f"Ezequias S. Santos\n"
        f"Agente Administrativo - NAQH & NSP"
    )

    word_bytes = None
    caminho_modelo = "modelo_memorando.docx"
    if os.path.exists(caminho_modelo):
        doc_word = Document(caminho_modelo)
        substituir_texto_protegendo_logos(doc_word, dados_memorando)
        word_io = io.BytesIO()
        doc_word.save(word_io)
        word_bytes = word_io.getvalue()
    else:
        st.error("Arquivo 'modelo_memorando.docx' não encontrado no servidor.")

    with col_word:
        if word_bytes:
            st.download_button(
                label="📄 WORD",
                data=word_bytes,
                file_name=f"{nome_base_arquivo}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"w_{status_efetivo}_{index}_{memo_idx}_{num_memo_limpo}"
            )

    with col_pdf:
        if word_bytes:
            pdf_bytes = converter_docx_para_pdf_bytes(word_bytes)
            if pdf_bytes:
                st.download_button(
                    label="📕 PDF",
                    data=pdf_bytes,
                    file_name=f"{nome_base_arquivo}.pdf",
                    mime="application/pdf",
                    key=f"p_{status_efetivo}_{index}_{memo_idx}_{num_memo_limpo}"
                )
            else:
                st.caption("⚠️ PDF indisponível")

    with col_copiar:
        st.code(corpo_email, language="text")

    st.markdown("---")
@st.cache_data
def carregar_planilha(arquivo):
    if arquivo.name.endswith(".csv"):
        return pd.read_csv(arquivo)
    return pd.read_excel(arquivo)

arquivo_planilha = st.file_uploader("📂 Carregue a planilha de notificações (.xlsx ou .csv)", type=["xlsx", "csv"])

if arquivo_planilha is not None:
    df = carregar_planilha(arquivo_planilha)

    fuso_brasilia = timezone(timedelta(hours=-3))
    data_extenso_envio = obter_data_por_extenso(datetime.now(fuso_brasilia))
    num_colunas = len(df.columns)

    registros_validos = []
    contagem_linhas = {"PENDENTE": 0, "ANALISE": 0, "ENVIADO": 0, "TRATATIVA": 0, "RETIFICAR": 0, "NAO_ENVIAR": 0}
    contagem_memos = {"PENDENTE": 0, "ANALISE": 0, "ENVIADO": 0, "TRATATIVA": 0, "RETIFICAR": 0, "NAO_ENVIAR": 0}
    lista_auditoria_pendentes = []

    for index, linha in df.iterrows():
        status, dados, qtd_memos = processar_linha(index, linha, num_colunas, data_extenso_envio)
        if dados:
            registros_validos.append(dados)

            memos_marcados_nesta_linha = 0
            for m_idx, m_obj in enumerate(dados["lista_memos"]):
                if m_obj["numero_memo"] != "SEM_MEMO":
                    if f"{index}_{m_idx}" in st.session_state["enviados_sessao"]:
                        memos_marcados_nesta_linha += 1
                    elif status == "PENDENTE":
                        lista_auditoria_pendentes.append(
                            f"Linha {index + 2} | Notif {dados['num_notif']} | Memo {m_obj['numero_memo']} "
                            f"({'Status: PENDENTE' if dados['status_escrito_na_planilha'] else 'Status em branco'})"
                        )

            # Na contagem de linhas da 1ª barra, só conta na categoria se o Status estava escrito na Coluna B
            if dados["status_escrito_na_planilha"]:
                if status != "ENVIADO" and qtd_memos > 0 and memos_marcados_nesta_linha == qtd_memos:
                    contagem_linhas["ENVIADO"] += 1
                else:
                    contagem_linhas[status] += 1

            if status == "ENVIADO":
                contagem_memos["ENVIADO"] += qtd_memos
            else:
                contagem_memos["ENVIADO"] += memos_marcados_nesta_linha
                contagem_memos[status] += max(0, qtd_memos - memos_marcados_nesta_linha)

    total_linhas_com_status = sum(contagem_linhas.values())
    total_memos_numerados = sum(contagem_memos.values())

    st.info(
        f"📊 **Resumo por Status na Planilha ({total_linhas_com_status} linhas):** "
        f"🔵 **{contagem_linhas['PENDENTE']}** Pendentes | "
        f"🟢 **{contagem_linhas['ENVIADO']}** Já Enviados | "
        f"🟡 **{contagem_linhas['TRATATIVA']}** Em Tratativa | "
        f"🟠 **{contagem_linhas['RETIFICAR']}** Retificar | "
        f"🔴 **{contagem_linhas['NAO_ENVIAR']}** Não Enviar | "
        f"⚪ **{contagem_linhas['ANALISE']}** Em Análise\n\n"
        f"📨 **Controle de Memorandos (Colunas P, U, Z, AD, AI):** "
        f"🟣 **{total_memos_numerados}** Total de Memorandos | "
        f"🟢 **{contagem_memos['ENVIADO']}** Memorandos Enviados | "
        f"🔵 **{contagem_memos['PENDENTE']}** Memorandos Faltando Enviar"
    )

    with st.expander(f"🔍 Conferir lista dos {contagem_memos['PENDENTE']} memorandos contados como Faltando Enviar"):
        for item_aud in lista_auditoria_pendentes:
            st.text(item_aud)

    col_busca, col_status, col_ordem = st.columns([2, 1.5, 1.2])

    with col_busca:
        termo_pesquisa = st.text_input(
            "🔍 Pesquisar por Nº da Notificação ou Nº do Memorando:",
            placeholder="Ex: 896 ou 1192"
        ).strip().upper()

    with col_status:
        filtro_status = st.selectbox(
            "📌 Filtrar por Status:",
            [
                "Todos",
                "Somente Pendentes",
                "Somente Em Tratativa",
                "Somente Retificar",
                "Somente Não Enviar",
                "Somente Em Análise",
                "Já Enviados"
            ]
        )

    with col_ordem:
        numeros_notif = [item["ordem_num"] for item in registros_validos if item["ordem_num"] != -1]
        menor_notif = min(numeros_notif) if numeros_notif else 0
        maior_notif = max(numeros_notif) if numeros_notif else 0

        opcao_maior_menor = f"Maior para o Menor ({maior_notif} → {menor_notif})"
        opcao_menor_maior = f"Menor para o Maior ({menor_notif} → {maior_notif})"

        ordem_exibicao = st.selectbox(
            "🔢 Ordem das Notificações:",
            [opcao_maior_menor, opcao_menor_maior]
        )

    reverso = (ordem_exibicao == opcao_maior_menor)
    registros_validos.sort(key=lambda item: (item["ordem_num"], item["index"]), reverse=reverso)

    encontrados = 0
    for dados in registros_validos:
        for memo_idx, memo in enumerate(dados["lista_memos"]):
            chave_item = f"{dados['index']}_{memo_idx}"
            marcado_sessao = chave_item in st.session_state["enviados_sessao"]
            status_atual = "ENVIADO" if (dados["status_envio"] == "ENVIADO" or marcado_sessao) else dados["status_envio"]

            if filtro_status == "Somente Pendentes" and status_atual != "PENDENTE":
                continue
            if filtro_status == "Somente Em Análise" and status_atual != "ANALISE":
                continue
            if filtro_status == "Somente Em Tratativa" and status_atual != "TRATATIVA":
                continue
            if filtro_status == "Somente Retificar" and status_atual != "RETIFICAR":
                continue
            if filtro_status == "Somente Não Enviar" and status_atual != "NAO_ENVIAR":
                continue
            if filtro_status == "Já Enviados" and status_atual != "ENVIADO":
                continue

            num_notif_str = str(dados["num_notif"]).upper()
            num_memo_str = str(memo["numero_memo"]).upper()

            if termo_pesquisa:
                if termo_pesquisa not in num_notif_str and termo_pesquisa not in num_memo_str:
                    continue

            encontrados += 1
            renderizar_memorando(
                index=dados["index"],
                memo_idx=memo_idx,
                memo=memo,
                linha=dados["linha"],
                num_notif=dados["num_notif"],
                data_extenso_envio=dados["data_extenso_envio"],
                dt_ocorr=dados["dt_ocorr"],
                dt_notif=dados["dt_notif"],
                onde_ocorreu=dados["onde_ocorreu"],
                tipo_incidente=dados["tipo_incidente"],
                classificacao_incidente=dados["classificacao_incidente"],
                descricao_notificacao=dados["descricao_notificacao"],
                nome_do_paciente=dados["nome_do_paciente"],
                leito_paciente=dados["leito_paciente"],
                setor_notificante_bruto=dados["setor_notificante_bruto"],
                sugestao_nsp=dados["sugestao_nsp"],
                turno_planilha=dados["turno_planilha"],
                status_envio=dados["status_envio"]
            )

    if encontrados == 0:
        st.warning("Nenhum memorando encontrado com esse filtro.")
