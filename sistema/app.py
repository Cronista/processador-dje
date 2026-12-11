import streamlit as st
import pandas as pd
import fitz  # PyMuPDF
import os
import re
import shutil
import numbers
from datetime import date, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font

from analise_dje import (
    TERMOS_CARGOS, TERMOS_ACAO, TERMO_MATRICULA, CONTA, NAO_CONTA, VERIFICAR, SAIU, NAO_SAIU,
    listar_pdfs, listar_pdfs_do_periodo, ler_paginas_pdf, dividir_em_atos, analisar_documento, BuscaPortarias,
    analisar_saidas_da_folha, analisar_estabilidade, matricula_para_planilha, formatar
)

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E VARIÁVEIS GERAIS
# ==========================================
st.set_page_config(page_title="Processador de DJE", page_icon="📄", layout="wide")

# Raiz do projeto (o app.py fica em <raiz>/sistema): os caminhos relativos das pastas de dados partem daqui,
# independentemente de onde o Streamlit foi iniciado.
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Os arquivos gerados ficam em Resultados/<AAAA-MM MÊS>/, uma pasta por competência do DO
PASTA_RESULTADOS = os.path.join(BASE_DIR, "Resultados")

MESES_EXTENSO = {
    1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
    5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
    9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"
}

# ==========================================
# FUNÇÕES AUXILIARES
# ==========================================

def resolver_caminho(caminho):
    caminho = os.path.expanduser(caminho.strip())
    if os.path.isabs(caminho):
        return caminho
    return os.path.normpath(os.path.join(BASE_DIR, caminho))

def pasta_da_competencia(mes, ano):
    """Pasta dos resultados de uma competência (ex.: Resultados/2026-11 NOVEMBRO), criada se não existir."""
    pasta = os.path.join(PASTA_RESULTADOS, f"{ano}-{mes:02d} {MESES_EXTENSO[mes]}")
    os.makedirs(pasta, exist_ok=True)
    return pasta

def nome_com_timestamp(nome_base, mes, ano):
    """Ex.: DO-exp_Processado_Agrupado_NOVEMBRO-2026_20261117_161727.xlsx"""
    nome, ext = os.path.splitext(nome_base)
    return f"{nome}_{MESES_EXTENSO[mes]}-{ano}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"

def listar_planilhas(prefixos_ignorados=()):
    """Planilhas .xlsx da pasta Resultados (caminho relativo a ela), da mais recente para a mais antiga."""
    arquivos = []
    for pasta, _, nomes in os.walk(PASTA_RESULTADOS):
        for f in nomes:
            if f.lower().endswith(".xlsx") and not f.startswith("~$") and not f.startswith(tuple(prefixos_ignorados)):
                arquivos.append(os.path.relpath(os.path.join(pasta, f), PASTA_RESULTADOS).replace(os.sep, "/"))
    return sorted(arquivos, key=lambda f: os.path.getmtime(os.path.join(PASTA_RESULTADOS, f)), reverse=True)

def converter_data(valor):
    """Converte o valor da coluna DATA (texto dd/mm/aaaa ou data do Excel) em datetime. None se inválido."""
    if isinstance(valor, datetime):  # inclui pd.Timestamp
        return valor
    try:
        return datetime.strptime(str(valor).strip(), "%d/%m/%Y")
    except ValueError:
        return None

def formatar_data(valor):
    data = converter_data(valor)
    return data.strftime("%d/%m/%Y") if data else str(valor)

def extrair_lista_paginas(valor):
    """Converte a coluna PÁGINAS em lista de números. Aceita '3, 5; 7', 12 ou 12.0 (célula editada no Excel)."""
    if pd.isna(valor):
        return []
    if isinstance(valor, numbers.Real):
        return [int(valor)]
    texto = str(valor).strip()
    if texto.upper() == "SEM":
        return []
    return [int(p) for p in re.split(r'[,;\s]+', texto) if p.isdigit()]

def ler_planilha_indice(caminho_planilha):
    if not caminho_planilha or not os.path.exists(caminho_planilha):
        return None, f"Planilha de índice não encontrada: {caminho_planilha or '(nenhuma selecionada)'}. Execute a Aba 1 primeiro."
    try:
        df = pd.read_excel(caminho_planilha)
    except Exception as e:
        return None, f"Não foi possível abrir a planilha {os.path.basename(caminho_planilha)}: {e}"
    faltando = [col for col in ("DATA", "PÁGINAS") if col not in df.columns]
    if faltando:
        return None, f"A planilha {os.path.basename(caminho_planilha)} não tem as colunas obrigatórias: {', '.join(faltando)}."
    return df, None

COLUNAS_TEXTO_LONGO = {"MOTIVO", "REFERÊNCIA", "TRECHO"}
CORES_RESULTADO = {CONTA: "C6EFCE", NAO_CONTA: "EDEDED", VERIFICAR: "FFEB9C", SAIU: "C6EFCE", NAO_SAIU: "EDEDED"}

def estilizar_planilha(arquivo):
    wb = load_workbook(arquivo)
    cor_cabecalho = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fonte_cabecalho = Font(bold=True, name='Calibri')
    alinhamento_centro = Alignment(horizontal="center", vertical="center")
    alinhamento_texto = Alignment(horizontal="left", vertical="top", wrap_text=True)
    borda_fina = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    for ws in wb.worksheets:
        cabecalhos = [cell.value for cell in ws[1]]
        for cell in ws[1]:
            cell.fill = cor_cabecalho
            cell.font = fonte_cabecalho
            cell.alignment = alinhamento_centro
            cell.border = borda_fina

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell, coluna in zip(row, cabecalhos):
                cell.alignment = alinhamento_texto if coluna in COLUNAS_TEXTO_LONGO else alinhamento_centro
                cell.border = borda_fina
                if coluna in ("RESULTADO", "SITUAÇÃO"):
                    # "VERIFICAR (dispensável)" usa a mesma cor de "VERIFICAR"
                    cor = CORES_RESULTADO.get(str(cell.value).split(" (")[0])
                    if cor:
                        cell.fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")

        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[column].width = min(max_length + 4, 60)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    wb.save(arquivo)

# ==========================================
# FUNÇÕES DE PROCESSAMENTO
# ==========================================

def gerar_indice_excel(caminhos_pdf, pastas_busca, arquivo_saida):
    """caminhos_pdf: DJEs do período da competência (pastas DO e Acervo).

    Retorna (índice ou None, detalhes por ato, mensagem, lista de erros por arquivo).

    Uma página entra no índice quando tem portaria de cargo/função ou apostila (ou "tornar sem efeito")
    com efeito financeiro. Apostilas que não puderam ser confirmadas também entram, marcadas em
    "PÁGINAS A VERIFICAR" e explicadas na aba "Detalhes" da planilha.
    """
    if not caminhos_pdf:
        return None, None, "Nenhum DJE do período foi encontrado nas pastas DO e Acervo.", []

    # As portarias citadas pelas apostilas são procuradas em todos os DJEs das pastas DO e Acervo
    busca = BuscaPortarias(pastas_busca)
    resultados = []
    detalhes = []
    erros = []
    barra_progresso = st.progress(0)

    for i, caminho in enumerate(caminhos_pdf):
        arquivo = os.path.basename(caminho)
        data_str = arquivo[:8]
        if data_str.isdigit():
            data_formatada = f"{data_str[6:8]}/{data_str[4:6]}/{data_str[:4]}"
        else:
            data_formatada = "Data Inválida"

        try:
            contadas, a_verificar, detalhes_do_dia = analisar_documento(caminho, busca)
            paginas_do_dia = contadas | a_verificar

            if paginas_do_dia:
                if data_formatada == "Data Inválida":
                    erros.append(f"{arquivo}: o nome não começa com a data no formato AAAAMMDD; a Aba 2 não conseguirá separar suas páginas.")
                resultados.append({
                    "DATA": data_formatada,
                    "PORTARIA": "CAI, DAI, DAS, APOSTILAS",
                    "PÁGINAS": ", ".join(str(p) for p in sorted(paginas_do_dia)),
                    "PÁGINAS A VERIFICAR": ", ".join(str(p) for p in sorted(a_verificar)),
                    "FOLHA": "PROCESSADO"
                })
            for d in detalhes_do_dia:
                detalhes.append({
                    "DATA": data_formatada,
                    "PÁGINA": ", ".join(str(p) for p in d["paginas"]),
                    "TIPO": d["tipo"],
                    "RESULTADO": d["resultado"],
                    "MOTIVO": d["motivo"],
                    "REFERÊNCIA": d["referencia"],
                    "TRECHO": d["trecho"],
                    "ARQUIVO": arquivo
                })
        except Exception as e:
            erros.append(f"Erro ao processar {arquivo}: {e}")

        barra_progresso.progress((i + 1) / len(caminhos_pdf))

    if not resultados:
        return None, None, "Nenhuma ocorrência encontrada nos PDFs.", erros

    df = pd.DataFrame(resultados)
    df_detalhes = pd.DataFrame(detalhes)
    # A primeira aba continua sendo o índice lido pelas Abas 2 e 3
    with pd.ExcelWriter(arquivo_saida) as writer:
        df.to_excel(writer, sheet_name="Índice", index=False)
        df_detalhes.to_excel(writer, sheet_name="Detalhes", index=False)
    estilizar_planilha(arquivo_saida)
    return df, df_detalhes, "Sucesso", erros

def apagar_pasta_separados(diretorio_destino, *pastas_de_diarios):
    """Apaga a pasta dos PDFs separados inteira. Retorna (quantidade de arquivos apagados, erro)."""
    destino = os.path.realpath(diretorio_destino)
    protegidas = [os.path.realpath(p) for p in (BASE_DIR, os.path.dirname(os.path.abspath(__file__)), PASTA_RESULTADOS,
                                                 os.path.expanduser("~"), *pastas_de_diarios) if p]
    # Nunca apaga a raiz do disco, a pasta do sistema, a dos PDFs na íntegra ou uma pasta que contenha alguma delas
    if os.path.dirname(destino) == destino or any(p == destino or p.startswith(destino + os.sep) for p in protegidas):
        return 0, (f"Por segurança, a pasta '{diretorio_destino}' não pode ser apagada (é a pasta do sistema, a dos PDFs "
                   "na íntegra ou contém uma delas). Corrija a \"Pasta dos PDFs Separados\" no menu lateral.")
    if not os.path.exists(destino):
        return 0, None
    total = sum(len(arquivos) for _, _, arquivos in os.walk(destino))
    # Renomeia antes de apagar: no Windows, com algum PDF aberto a renomeação falha por inteiro e nada é apagado
    # (apagar direto deixaria a pasta pela metade)
    lixo = f"{destino}.apagando_{datetime.now():%Y%m%d_%H%M%S}"
    try:
        os.rename(destino, lixo)
    except OSError as e:
        return 0, (f"Não foi possível apagar a pasta '{diretorio_destino}' (nada foi apagado): {e}. Feche os PDFs dessa "
                   "pasta que estiverem abertos (e a própria pasta no Explorador de Arquivos) e tente de novo.")
    shutil.rmtree(lixo, ignore_errors=True)
    return total, None

def separar_pdfs(caminho_planilha, diretorio_integra, diretorio_destino, sobrescrever=False, diretorio_acervo=None):
    """Separa as páginas da planilha em <destino>/<DD MÊS>/<NN>.pdf.

    O DJE de cada data é procurado na pasta dos PDFs na íntegra e, se não estiver lá, no Acervo
    (para separar uma planilha de competência passada).
    Com sobrescrever=True, a pasta de destino é apagada inteira antes, para que fiquem só as páginas da planilha.
    """
    df, erro = ler_planilha_indice(caminho_planilha)
    if erro:
        return False, [erro]

    if not os.path.exists(diretorio_integra):
        return False, [f"Diretório de PDFs na íntegra não encontrado: {diretorio_integra}"]

    # Primeiro arquivo de cada nome: o da pasta DO vale sobre o do Acervo
    pdfs_integra = {}
    for pasta in (diretorio_integra, diretorio_acervo):
        if pasta and os.path.isdir(pasta):
            for f in listar_pdfs(pasta):
                pdfs_integra.setdefault(f, os.path.join(pasta, f))
    logs = []

    if sobrescrever:
        apagados, erro = apagar_pasta_separados(diretorio_destino, diretorio_integra, diretorio_acervo)
        if erro:
            return False, [erro]
        logs.append(f"Pasta '{diretorio_destino}' apagada antes da separação ({apagados} arquivo(s) removido(s)).")

    for _, row in df.iterrows():
        lista_paginas = extrair_lista_paginas(row['PÁGINAS'])
        if not lista_paginas:
            continue

        data = converter_data(row['DATA'])
        if not data:
            logs.append(f"Aviso: linha com data inválida ignorada ({row['DATA']}).")
            continue

        nome_pasta_dia = f"{data.day:02d} {MESES_EXTENSO[data.month]}"
        prefixo_data = data.strftime("%Y%m%d")

        pdf_principal = next((f for f in sorted(pdfs_integra) if f.startswith(prefixo_data)), None)
        if not pdf_principal:
            logs.append(f"Aviso: PDF na íntegra com prefixo {prefixo_data} não foi encontrado em {diretorio_integra} "
                        "nem no Acervo.")
            continue

        caminho_pasta_dia = os.path.join(diretorio_destino, nome_pasta_dia)
        os.makedirs(caminho_pasta_dia, exist_ok=True)

        try:
            with fitz.open(pdfs_integra[pdf_principal]) as doc:
                for num_pagina in lista_paginas:
                    idx_pagina = num_pagina - 1
                    if not 0 <= idx_pagina < len(doc):
                        logs.append(f"Erro: Página {num_pagina} está fora dos limites do documento {pdf_principal}.")
                        continue

                    nome_saida_pdf = f"{num_pagina:02d}.pdf"
                    caminho_saida = os.path.join(caminho_pasta_dia, nome_saida_pdf)
                    if os.path.exists(caminho_saida) and not sobrescrever:
                        logs.append(f"Mantida (já existia): {nome_pasta_dia} -> {nome_saida_pdf}")
                        continue

                    with fitz.open() as novo_doc:
                        novo_doc.insert_pdf(doc, from_page=idx_pagina, to_page=idx_pagina)
                        novo_doc.save(caminho_saida)
                    logs.append(f"Extraída com sucesso: {nome_pasta_dia} -> {nome_saida_pdf}")
        except Exception as e:
            logs.append(f"Erro ao processar o arquivo {pdf_principal}: {e}")

    return True, logs

def distribuir_paginas(caminho_planilha, nomes_equipe):
    if not nomes_equipe:
        return None, "Informe ao menos um membro na Equipe de Revisão (menu lateral)."

    df, erro = ler_planilha_indice(caminho_planilha)
    if erro:
        return None, erro

    todas_paginas = []
    for _, row in df.iterrows():
        data = formatar_data(row['DATA'])
        for p in extrair_lista_paginas(row['PÁGINAS']):
            todas_paginas.append((data, p))

    total_paginas = len(todas_paginas)
    if total_paginas == 0:
        return None, "Nenhuma página para distribuir na planilha informada."

    # Divisão equilibrada: as páginas que sobram vão uma para cada membro, a partir do primeiro,
    # de modo que ninguém fique com mais de uma página de diferença em relação aos demais.
    base_qtd, sobra = divmod(total_paginas, len(nomes_equipe))
    distribuicao = {}
    inicio = 0
    for i, nome in enumerate(nomes_equipe):
        qtd = base_qtd + (1 if i < sobra else 0)
        distribuicao[nome] = todas_paginas[inicio : inicio + qtd]
        inicio += qtd

    texto_saida = ""
    for nome in nomes_equipe:
        qtd = len(distribuicao[nome])
        texto_saida += f"**{nome}** ({qtd} {'página' if qtd == 1 else 'páginas'})\n"
        paginas_por_data = {}
        for data, pag in distribuicao[nome]:
            paginas_por_data.setdefault(data, []).append(str(pag))

        for data, pags in paginas_por_data.items():
            texto_saida += f"- {data}: {', '.join(pags)}\n"
        texto_saida += "\n"

    return texto_saida, total_paginas

def extrair_texto_portarias(caminhos_pdf, arquivo_saida_txt):
    """caminhos_pdf: DJEs do período da competência. Retorna (quantidade de portarias, mensagem, lista de erros)."""
    if not caminhos_pdf:
        return 0, "Nenhum DJE do período foi encontrado nas pastas DO e Acervo.", []

    contador_total = 0
    erros = []
    barra_progresso = st.progress(0)

    with open(arquivo_saida_txt, 'w', encoding='utf-8') as arquivo_txt:
        for i, caminho in enumerate(caminhos_pdf):
            arquivo = os.path.basename(caminho)
            try:
                atos, _ = dividir_em_atos(ler_paginas_pdf(caminho))
                for ato in atos:
                    if ato.tipo != "portaria":
                        continue
                    bloco = ato.texto
                    if TERMOS_CARGOS.search(bloco) and TERMOS_ACAO.search(bloco) and TERMO_MATRICULA.search(bloco):
                        bloco_limpo = re.sub(r'\s+', ' ', bloco).strip()
                        arquivo_txt.write(bloco_limpo + "\n\n\n")
                        contador_total += 1
            except Exception as e:
                erros.append(f"Erro ao processar {arquivo}: {e}")

            barra_progresso.progress((i + 1) / len(caminhos_pdf))

    return contador_total, "Sucesso", erros

def gerar_estabilidade(caminhos_pdf, caminho_xlsx):
    """Relatório de estabilidade provisória no formato da folha (modelo "D.O. ESTABILIDADE FOLHA <MÊS> <ANO>.xlsx"):
    matrícula(s), D.O. (data do DJE), verificado em (data da geração) e OBS. Gera o arquivo mesmo sem casos.

    Retorna (registros, lista de erros por arquivo)."""
    registros, erros = analisar_estabilidade(caminhos_pdf)
    registros.sort(key=lambda r: (r["data"] or date.min, r["pagina"]))
    hoje = datetime.combine(date.today(), datetime.min.time())

    wb = Workbook()
    ws = wb.active
    ws.title = "Planilha1"
    ws.append(["matrícula(s)", "D.O.", "verificado em ", "OBS"])
    ws["B1"].number_format = "d/m;@"
    for r in registros:
        data_do = datetime.combine(r["data"], datetime.min.time()) if r["data"] else r["arquivo"]
        obs = r["obs"] or ("" if r["matricula"] else f"conferir: {r['servidor']}")
        ws.append([matricula_para_planilha(r["matricula"]), data_do, hoje, obs])
        for celula in (ws.cell(ws.max_row, 2), ws.cell(ws.max_row, 3)):
            celula.number_format = "d-mmm"
    for coluna, largura in {"A": 13.7, "B": 10.7, "C": 13.7, "D": 11.0, "E": 9.6}.items():
        ws.column_dimensions[coluna].width = largura
    wb.save(caminho_xlsx)
    return registros, erros

def gerar_saidas_da_folha(caminhos_pdf, caminho_base):
    """caminhos_pdf: DJEs do período da competência. caminho_base: caminho dos arquivos gerados, sem extensão
    (recebem .xlsx e .txt).

    Retorna (DataFrame ou None, caminho do Excel, caminho do TXT, mensagem, lista de erros por arquivo)."""
    if not caminhos_pdf:
        return None, None, None, "Nenhum DJE do período foi encontrado nas pastas DO e Acervo.", []

    barra_progresso = st.progress(0)
    registros, erros = analisar_saidas_da_folha(caminhos_pdf, barra_progresso.progress)
    if not registros:
        return None, None, None, "Nenhuma exoneração de comissionado ou requisitado (CAI, DAI, DAS) foi encontrada.", erros

    df = pd.DataFrame([{
        "DATA": formatar(r["data"]) if r["data"] else "Data Inválida",
        "PÁGINA": r["pagina"],
        "SERVIDOR": r["servidor"],
        "MATRÍCULA": r["matricula"],
        "VÍNCULO": r["vinculo"],
        "CARGO/FUNÇÃO": r["simbolo"],
        "A CONTAR DE": formatar(r["a_contar"]) if r["a_contar"] else "",
        "PORTARIA": r["portaria"],
        "SITUAÇÃO": r["situacao"],
        "MOTIVO": r["motivo"],
        # Texto completo do ato (o Excel aceita até 32.767 caracteres por célula)
        "TRECHO": re.sub(r'\s+', ' ', r["texto"]).strip()[:32000],
        "ARQUIVO": r["arquivo"]
    } for r in registros])

    caminho_xlsx = caminho_base + ".xlsx"
    caminho_txt = caminho_base + ".txt"
    df.to_excel(caminho_xlsx, sheet_name="Saídas da folha", index=False)
    estilizar_planilha(caminho_xlsx)

    # O TXT traz o texto das portarias de quem saiu da folha (e dos casos a verificar), como na Aba 4
    with open(caminho_txt, 'w', encoding='utf-8') as arquivo_txt:
        for r in registros:
            if r["situacao"] == NAO_SAIU:
                continue
            data = formatar(r["data"]) if r["data"] else "Data Inválida"
            arquivo_txt.write(f"[{r['situacao']}] {data}, p. {r['pagina']} - {r['servidor']}\n")
            arquivo_txt.write(re.sub(r'\s+', ' ', r["texto"]).strip() + "\n\n\n")

    return df, caminho_xlsx, caminho_txt, "Sucesso", erros

# ==========================================
# INTERFACE DO USUÁRIO (UI)
# ==========================================

st.title("📄 Sistema de Processamento - DJE")
st.markdown("Automação de extração de portarias de requisitados, separação de páginas e distribuição de metas da equipe.")

# A Aba 1 grava aqui a planilha que acabou de gerar; ela é aplicada antes de o seletor ser desenhado
if 'planilha_recem_gerada' in st.session_state:
    st.session_state.planilha_ativa = st.session_state.pop('planilha_recem_gerada')

# --- MENU LATERAL (CONFIGURAÇÕES) ---
with st.sidebar:
    # Competência do DO: obrigatória para gerar arquivos (Abas 1, 4 e 5). Vai no nome dos arquivos e na pasta
    # Resultados/<AAAA-MM MÊS>/. Começa vazia de propósito, para que seja escolhida a cada uso.
    st.header("📅 Competência do DO (obrigatório)")
    col_mes, col_ano = st.columns([3, 2])
    mes_competencia = col_mes.selectbox(
        "Mês", list(MESES_EXTENSO), index=None, format_func=MESES_EXTENSO.get,
        placeholder="Selecione o mês", key="mes_competencia"
    )
    ano_competencia = int(col_ano.number_input("Ano", min_value=2020, max_value=2100, step=1,
                                               value=datetime.now().year, key="ano_competencia"))
    competencia_ok = mes_competencia is not None
    if competencia_ok:
        competencia = f"{MESES_EXTENSO[mes_competencia]} {ano_competencia}"
        st.caption(f"Os arquivos gerados vão para `Resultados/{ano_competencia}-{mes_competencia:02d} "
                   f"{MESES_EXTENSO[mes_competencia]}`.")
    else:
        competencia = None
        st.warning("Selecione o mês do DO para gerar arquivos nas Abas 1, 4 e 5.")

    # Período do DO: as Abas 1, 4 e 5 leem os DJEs com data entre essas duas, nas pastas DO e Acervo.
    # Sem valor sugerido: as datas são digitadas a cada uso (decisão do usuário, 11/12/2026).
    st.markdown("**Período do DO** (data dos DJEs, obrigatório)")
    col_ini, col_fim = st.columns(2)
    inicio_periodo = col_ini.date_input("De", value=None, format="DD/MM/YYYY", key="inicio_periodo")
    fim_periodo = col_fim.date_input("Até", value=None, format="DD/MM/YYYY", key="fim_periodo")
    area_periodo = st.container()  # preenchida depois que as pastas são lidas

    st.divider()
    st.header("⚙️ Configurações de Diretórios")
    diretorio_integra = resolver_caminho(st.text_input("Pasta dos PDFs na Íntegra", value="./DO"))
    diretorio_separados = resolver_caminho(st.text_input("Pasta dos PDFs Separados", value="./DJE_Separados"))
    diretorio_acervo = resolver_caminho(st.text_input(
        "Pasta do Acervo (DJEs anteriores)",
        value="./Acervo",
        help="DJEs de datas anteriores, com o mesmo padrão de nome (AAAAMMDD...). Os DJEs do período escolhido "
             "são procurados aqui e na pasta dos PDFs na Íntegra; também é usado para consultar a portaria original "
             "citada em apostilas."
    ))

    caminhos_periodo = []
    with area_periodo:
        if inicio_periodo is None or fim_periodo is None:
            st.warning("Informe as datas inicial e final dos DJEs do DO.")
        elif inicio_periodo > fim_periodo:
            st.error("A data inicial é posterior à final.")
        else:
            caminhos_periodo = listar_pdfs_do_periodo([diretorio_integra, diretorio_acervo], inicio_periodo, fim_periodo)
            no_do = sum(os.path.realpath(os.path.dirname(c)) == os.path.realpath(diretorio_integra) for c in caminhos_periodo)
            if caminhos_periodo:
                dia = lambda c: datetime.strptime(os.path.basename(c)[:8], "%Y%m%d").strftime("%d/%m/%Y")
                st.caption(f"{len(caminhos_periodo)} DJE(s) no período ({no_do} na pasta DO, "
                           f"{len(caminhos_periodo) - no_do} no Acervo): o primeiro é de {dia(caminhos_periodo[0])} "
                           f"e o último de {dia(caminhos_periodo[-1])}.")
            else:
                st.error("Nenhum DJE desse período nas pastas DO e Acervo.")
    pronto = competencia_ok and bool(caminhos_periodo)

    st.divider()
    st.header("🗂️ Padrão de Nomenclatura")
    planilha_base = st.text_input("Nome Base da Planilha", value="DO-exp_Processado_Agrupado.xlsx")
    txt_base = st.text_input("Nome Base do TXT", value="Portarias_requisitados.txt")
    saidas_base = st.text_input("Nome Base das Saídas da Folha", value="Saidas_da_folha",
                                help="Usado na planilha (.xlsx) e no texto (.txt) gerados na Aba 5.")
    estabilidade_base = st.text_input("Nome Base da Estabilidade", value="D.O. ESTABILIDADE FOLHA.xlsx",
                                      help="Relatório de estabilidade provisória gerado na Aba 5.")

    # Seletor da planilha usada nas Abas 2 e 3: lista os arquivos da pasta, então sobrevive a recarregar a página
    # e permite usar uma planilha antiga ou corrigida à mão no Excel.
    # As planilhas da Aba 5 (saídas e estabilidade) não são índices de páginas e ficam fora da lista
    ignorar = [p for p in (saidas_base.strip(), os.path.splitext(estabilidade_base.strip())[0], "D.O. ESTABILIDADE") if p]
    planilhas_disponiveis = listar_planilhas(prefixos_ignorados=ignorar)
    if planilhas_disponiveis:
        if st.session_state.get('planilha_ativa') not in planilhas_disponiveis:
            st.session_state.planilha_ativa = planilhas_disponiveis[0]
        st.selectbox(
            "📌 Planilha usada nas Abas 2 e 3",
            planilhas_disponiveis,
            key='planilha_ativa',
            help="Lista as planilhas .xlsx da pasta Resultados (todas as competências), da mais recente para a mais antiga."
        )
        caminho_planilha_ativa = os.path.join(PASTA_RESULTADOS, st.session_state.planilha_ativa)
    else:
        st.info("📌 Nenhuma planilha de índice encontrada. Gere uma na Aba 1.")
        caminho_planilha_ativa = None

    st.divider()
    st.header("👥 Equipe de Revisão")
    equipe_input = st.text_area("Membros (um por linha)", value="Álvaro\nSidnei\nCatiane\nFred")
    nomes_equipe = [nome.strip() for nome in equipe_input.split('\n') if nome.strip()]

nome_planilha_ativa = os.path.basename(caminho_planilha_ativa) if caminho_planilha_ativa else "nenhuma"

# --- ABAS DE NAVEGAÇÃO ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 1. Indexação (Excel)",
    "✂️ 2. Separação de Páginas",
    "👥 3. Distribuição",
    "📝 4. Extração de Texto (Requisitados)",
    "🚪 5. Saídas da Folha e Estabilidade"
])

with tab1:
    st.subheader("Gerar Planilha de Ocorrências no DJE")
    st.write(
        "Varre os arquivos na íntegra buscando portarias com incidência de cargos (CAI, DAI, DAS) e ações administrativas, "
        "e apostilas (ou atos que tornam portarias sem efeito) com efeito financeiro. Quando a apostila não é clara, "
        "a portaria original é consultada na pasta dos PDFs na Íntegra e no Acervo."
    )
    if not os.path.isdir(diretorio_acervo):
        st.caption(f"ℹ️ A pasta do Acervo (`{diretorio_acervo}`) não existe: apostilas que citam DJEs fora do período ficarão como \"a verificar\".")

    if not pronto:
        st.info("📅 Informe a competência e o período do DO no menu lateral para gerar a planilha.")
    if st.button("▶️ Mapear e Gerar Excel", type="primary", disabled=not pronto):
        with st.spinner("Analisando páginas do DJE..."):
            pasta = pasta_da_competencia(mes_competencia, ano_competencia)
            caminho_saida = os.path.join(pasta, nome_com_timestamp(planilha_base, mes_competencia, ano_competencia))
            arquivo_saida = os.path.relpath(caminho_saida, PASTA_RESULTADOS).replace(os.sep, "/")
            df, df_detalhes, msg, erros = gerar_indice_excel(caminhos_periodo, [diretorio_integra, diretorio_acervo],
                                                             caminho_saida)
        # O resultado fica guardado na sessão e a página é recarregada para o seletor do menu lateral
        # já aparecer com a planilha nova selecionada.
        st.session_state.resultado_indice = {"arquivo": arquivo_saida, "df": df, "detalhes": df_detalhes, "msg": msg, "erros": erros}
        if df is not None:
            st.session_state.planilha_recem_gerada = arquivo_saida
        st.rerun()

    resultado = st.session_state.get('resultado_indice')
    if resultado:
        if resultado["df"] is not None:
            st.success(f"Arquivo 'Resultados/{resultado['arquivo']}' gerado com sucesso! "
                       "As próximas abas já estão configuradas para utilizá-lo.")
            st.dataframe(resultado["df"], width="stretch")

            detalhes = resultado["detalhes"]
            apostilas = detalhes[detalhes["TIPO"] != "Portaria"]
            a_verificar = (resultado["df"]["PÁGINAS A VERIFICAR"] != "").sum()
            if a_verificar:
                st.warning(f"⚠️ {a_verificar} dia(s) têm páginas incluídas por apostilas que precisam de conferência manual "
                           "(coluna \"PÁGINAS A VERIFICAR\"). O motivo está na aba \"Detalhes\" da planilha.")
            with st.expander(f"📎 Apostilas e \"tornar sem efeito\" analisados ({len(apostilas)})"):
                st.dataframe(apostilas, width="stretch", hide_index=True)
        else:
            st.error(resultado["msg"])
        if resultado["erros"]:
            with st.expander(f"⚠️ {len(resultado['erros'])} aviso(s) durante a leitura dos PDFs", expanded=True):
                for erro in resultado["erros"]:
                    st.text(erro)

with tab2:
    st.subheader("Separação de Páginas Específicas")
    st.write(f"Extrai as páginas identificadas no índice atual (`{nome_planilha_ativa}`) e organiza na pasta de destino.")
    sobrescrever = st.checkbox(
        "Sobrescrever páginas já separadas (apaga a pasta inteira antes)",
        value=False,
        help="Marcado, a pasta dos PDFs separados é apagada inteira (todas as datas) antes da separação, para que "
             "fiquem só as páginas da planilha. Desmarcado, as páginas que já existem são mantidas e só as que "
             "faltam são criadas."
    )
    if sobrescrever:
        st.warning(f"⚠️ Ao separar, a pasta '{diretorio_separados}' será apagada inteira, com todas as datas.")

    if st.button("▶️ Separar PDFs"):
        with st.spinner("Extraindo e organizando páginas em novos arquivos..."):
            sucesso, logs = separar_pdfs(caminho_planilha_ativa, diretorio_integra, diretorio_separados, sobrescrever,
                                         diretorio_acervo)
            if sucesso:
                problemas = [log for log in logs if log.startswith(("Erro", "Aviso"))]
                if problemas:
                    st.warning(f"⚠️ Separação finalizada com {len(problemas)} problema(s). "
                               f"Os arquivos foram salvos em '{diretorio_separados}'.")
                    for problema in problemas:
                        st.text(problema)
                else:
                    st.success(f"Processo de separação finalizado! Os arquivos foram salvos em '{diretorio_separados}'.")
                with st.expander("Ver Detalhes do Log de Separação"):
                    for log in logs:
                        st.text(log)
            else:
                st.error("\n".join(logs))

with tab3:
    st.subheader("Distribuição da Carga de Trabalho")
    st.write(f"Divide de forma equilibrada as páginas mapeadas no índice atual (`{nome_planilha_ativa}`) entre a equipe.")

    if st.button("▶️ Calcular Distribuição"):
        texto_dist, total = distribuir_paginas(caminho_planilha_ativa, nomes_equipe)
        if texto_dist:
            st.success(f"Divisão concluída! {total} páginas distribuídas entre {len(nomes_equipe)} servidores.")
            st.markdown(texto_dist)
        else:
            st.error(total)

with tab4:
    st.subheader("Consolidação de Portarias de Requisitados")
    st.write("Filtra e extrai o texto literal exclusivamente das portarias associadas a servidores requisitados (matrículas iniciadas com 5).")

    if not pronto:
        st.info("📅 Informe a competência e o período do DO no menu lateral para gerar o TXT.")
    if st.button("▶️ Extrair Portarias (TXT)", disabled=not pronto):
        with st.spinner("Varrendo documentos e isolando atos de requisitados..."):
            arquivo_txt_saida = nome_com_timestamp(txt_base, mes_competencia, ano_competencia)
            caminho_txt_saida = os.path.join(pasta_da_competencia(mes_competencia, ano_competencia), arquivo_txt_saida)

            total_portarias, msg, erros = extrair_texto_portarias(caminhos_periodo, caminho_txt_saida)
            if total_portarias > 0:
                st.success(f"Processo concluído! {total_portarias} portarias foram compiladas no arquivo '{arquivo_txt_saida}'.")

                with open(caminho_txt_saida, "rb") as f:
                    st.download_button(
                        label="📥 Baixar Portarias Consolidadas (TXT)",
                        data=f.read(),
                        file_name=arquivo_txt_saida,
                        mime="text/plain"
                    )
            else:
                st.warning(f"Nenhuma portaria de requisitados foi extraída. Detalhes: {msg}")

            if erros:
                with st.expander(f"⚠️ {len(erros)} PDF(s) não puderam ser lidos", expanded=True):
                    for erro in erros:
                        st.text(erro)

with tab5:
    st.subheader("Saídas da Folha: Exoneração de Comissionados e Requisitados")
    st.write(
        "Lista exonerações e dispensas de cargo/função (CAI, DAI, DAS) de servidores sem vínculo efetivo: "
        "exclusivamente comissionados (\"Comissionado\" ou matrícula 4000…) e requisitados (matrícula 5…). "
        "Técnicos, Analistas, Técnicos Judiciários e Oficiais de Justiça são estáveis e não entram. "
        "Quem for renomeado no mesmo DJE ou em um DJE posterior do período não sai da folha, "
        "nem quem tiver estabilidade provisória mencionada no ato de exoneração."
    )
    st.write(
        "Gera também o relatório de **estabilidade provisória** da folha (matrícula, D.O., verificado em, OBS): "
        "toda exoneração ou dispensa do período que menciona estabilidade provisória, de efetivos ou comissionados."
    )

    if not pronto:
        st.info("📅 Informe a competência e o período do DO no menu lateral para verificar as saídas da folha.")
    if st.button("▶️ Verificar Saídas da Folha e Estabilidade", disabled=not pronto):
        with st.spinner("Procurando exonerações, renomeações e estabilidades provisórias..."):
            pasta = pasta_da_competencia(mes_competencia, ano_competencia)
            caminho_base = os.path.join(pasta, nome_com_timestamp(saidas_base, mes_competencia, ano_competencia))
            df, caminho_xlsx, caminho_txt, msg, erros = gerar_saidas_da_folha(caminhos_periodo, caminho_base)
            caminho_estab = os.path.join(pasta, nome_com_timestamp(estabilidade_base, mes_competencia, ano_competencia))
            estabilidades, _ = gerar_estabilidade(caminhos_periodo, caminho_estab)
        # Guardado na sessão para que os botões de download continuem disponíveis
        st.session_state.resultado_saidas = {"df": df, "xlsx": caminho_xlsx, "txt": caminho_txt, "msg": msg,
                                             "erros": erros, "estab": caminho_estab, "estabilidades": estabilidades}

    resultado = st.session_state.get('resultado_saidas')
    if resultado:
        estabilidades = resultado["estabilidades"]
        st.markdown(f"**Estabilidade provisória:** {len(estabilidades)} caso(s) no período.")
        if estabilidades:
            st.dataframe(pd.DataFrame([{
                "MATRÍCULA": r["matricula"], "D.O.": formatar(r["data"]) if r["data"] else r["arquivo"],
                "PÁGINA": r["pagina"], "SERVIDOR": r["servidor"], "OBS": r["obs"]} for r in estabilidades]),
                width="stretch", hide_index=True)
        if os.path.exists(resultado["estab"]):
            with open(resultado["estab"], "rb") as f:
                st.download_button("📥 Baixar Estabilidade Provisória (Excel)", data=f.read(),
                                   file_name=os.path.basename(resultado["estab"]), on_click="ignore",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.divider()
        st.markdown("**Saídas da folha**")
        df = resultado["df"]
        if df is not None:
            contagem = df["SITUAÇÃO"].value_counts()
            col1, col2, col3 = st.columns(3)
            col1.metric("Saíram da folha", int(contagem.get(SAIU, 0)))
            col2.metric("Renomeados (não saíram)", int(contagem.get(NAO_SAIU, 0)))
            col3.metric("A verificar", int(contagem.get(VERIFICAR, 0)))
            st.dataframe(df.drop(columns=["TRECHO"]), width="stretch", hide_index=True)

            col_xlsx, col_txt = st.columns(2)
            for coluna, caminho, rotulo, mime in [
                (col_xlsx, resultado["xlsx"], "📥 Baixar Planilha (Excel)", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                (col_txt, resultado["txt"], "📥 Baixar Portarias (TXT)", "text/plain"),
            ]:
                if os.path.exists(caminho):
                    with open(caminho, "rb") as f:
                        coluna.download_button(label=rotulo, data=f.read(), file_name=os.path.basename(caminho),
                                               mime=mime, on_click="ignore")
        else:
            st.warning(resultado["msg"])

        if resultado["erros"]:
            with st.expander(f"⚠️ {len(resultado['erros'])} PDF(s) não puderam ser lidos", expanded=True):
                for erro in resultado["erros"]:
                    st.text(erro)
