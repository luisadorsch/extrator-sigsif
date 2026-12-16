# Copyright (c) 2026 Luísa Dorsch Ferreira
# Projeto: Extrator de dados do SIGSIF
# Finalidade: extração, organização e exportação de informações para Excel.
# Aplicação: https://habilitados-pais.streamlit.app/

# Bibliotecas padrão do Python: execução assíncrona, caminhos de arquivos,
# expressões regulares, arquivos temporários e execução de outros programas.
import asyncio
import os
import re
import tempfile
import subprocess
import sys
from pathlib import Path

# Bibliotecas externas:
# fitz (PyMuPDF) lê o PDF, pandas monta a tabela, streamlit cria a interface
# web e playwright controla o navegador que acessa o SIGSIF.
import fitz
import pandas as pd
import streamlit as st
from playwright.async_api import async_playwright


# Endereço da consulta no SIGSIF e código da área "CARNE" no formulário do site.
URL_SIGSIF = (
    "https://sigsif.agricultura.gov.br/"
    "sigsif_cons/%21ap_exportador_nac_pais_rep_net"
)
VALOR_AREA_CARNE = "1"


# Limpa um texto: troca sequências de espaços e quebras de linha por um único
# espaço e remove os espaços do início e do fim.
def normalizar_texto(texto):
    return re.sub(r"\s+", " ", texto).strip()


# Verifica se o texto tem formato de número de S.I.F. (de 1 a 5 dígitos).
# Retorna True ou False.
def eh_sif(texto):
    return bool(re.fullmatch(r"\d{1,5}", texto.strip()))


# Verifica se o texto tem formato de data (dd/mm/aaaa).
# Confere apenas o formato, não se a data existe no calendário.
def eh_data(texto):
    return bool(re.fullmatch(r"\d{2}/\d{2}/\d{4}", texto.strip()))


# Encontra os números de S.I.F. de uma página do PDF.
def localizar_sifs(page):
    # Cada palavra vem com suas coordenadas na página (x = horizontal,
    # y = vertical) e com os números de bloco, linha e posição.
    palavras = page.get_text("words")
    sifs = []
    for w in palavras:
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Considera S.I.F. apenas os números que estão na faixa horizontal
        # da coluna de S.I.F. (x entre 220 e 260).
        if 220 <= x0 <= 260 and eh_sif(texto):
            sifs.append({"sif": texto.strip(), "y": y0})
    # Retorna os S.I.F. ordenados de cima para baixo.
    return sorted(sifs, key=lambda x: x["y"])


# Monta o nome do estabelecimento de um S.I.F.
# y_inicio e y_fim delimitam a faixa vertical que pertence àquele S.I.F.
def extrair_estabelecimento(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna do estabelecimento (x de 55 a 220).
        if 55 <= x0 < 220 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura (de cima para baixo, da esquerda para a
    # direita) e junta as palavras em um único texto.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Monta o nome do município de um S.I.F.
def extrair_municipio(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna do município (x de 295 a 410).
        if 295 <= x0 < 410 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura e junta as palavras.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Obtém a UF (estado) de um S.I.F.
def extrair_uf(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna da UF (x de 260 a 295).
        if 260 <= x0 < 295 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura e junta as palavras.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Identifica os produtos de uma página, juntando em um só os nomes que
# ocupam mais de uma linha.
def localizar_produtos(page):
    palavras = page.get_text("words")
    linhas = {}
    # 1ª etapa: separa as palavras da coluna de produtos (x de 400 a 650),
    # ignorando o topo e o rodapé (y fora de 100 a 560), e as agrupa por linha.
    for w in palavras:
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        if 400 <= x0 < 650 and 100 <= y0 <= 560:
            chave = (bloco, linha)
            if chave not in linhas:
                linhas[chave] = {"bloco": bloco, "linha": linha, "y": y0, "palavras": []}
            linhas[chave]["palavras"].append(w)

    # 2ª etapa: ordena as linhas de cima para baixo e monta o texto de cada
    # uma, com as palavras da esquerda para a direita.
    linhas_ordenadas = sorted(linhas.values(), key=lambda x: x["y"])
    linhas_texto = []
    for item in linhas_ordenadas:
        palavras_linha = sorted(item["palavras"], key=lambda x: x[0])
        texto = normalizar_texto(" ".join(w[4] for w in palavras_linha))
        if texto:
            linhas_texto.append({
                "texto": texto, "y": item["y"],
                "bloco": item["bloco"], "linha": item["linha"]
            })

    # 3ª etapa: junta as linhas em produtos.
    produtos = []
    produto_atual = None
    bloco_atual = None
    for linha in linhas_texto:
        texto = linha["texto"]
        bloco = linha["bloco"]
        # Mudança de bloco no PDF: guarda o produto anterior e inicia um novo.
        if bloco != bloco_atual:
            if produto_atual is not None:
                produtos.append(produto_atual)
            produto_atual = {
                "produto": texto, "y": linha["y"],
                "data_validade": "", "data_suspensao": ""
            }
            bloco_atual = bloco
            continue
        # No mesmo bloco, uma linha que começa com "PRODUTOS" também inicia
        # um novo produto.
        if texto.upper().startswith("PRODUTOS"):
            if produto_atual is not None:
                produtos.append(produto_atual)
            produto_atual = {
                "produto": texto, "y": linha["y"],
                "data_validade": "", "data_suspensao": ""
            }
        # Caso contrário, a linha é continuação do produto atual.
        elif produto_atual is not None:
            produto_atual["produto"] = normalizar_texto(produto_atual["produto"] + " " + texto)

    # Guarda o último produto, que ainda não havia sido adicionado.
    if produto_atual is not None:
        produtos.append(produto_atual)
    return produtos


# Encontra as datas de validade e de suspensão de uma página.
def localizar_datas(page):
    validades, suspensoes = [], []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Ignora o que não é data e o que está no topo ou no rodapé.
        if not eh_data(texto) or y0 < 100 or y0 > 560:
            continue
        # O centro horizontal da palavra indica a qual coluna a data pertence.
        cx = (x0 + x1) / 2
        if 650 <= cx <= 720:
            validades.append({"data_validade": texto.strip(), "y": y0})
        elif 740 <= cx <= 800:
            suspensoes.append({"data_suspensao": texto.strip(), "y": y0})
    # Retorna as duas listas ordenadas de cima para baixo.
    return {
        "validades": sorted(validades, key=lambda x: x["y"]),
        "suspensoes": sorted(suspensoes, key=lambda x: x["y"])
    }


# Extrai o texto de um produto dentro da faixa vertical informada
# (do início deste produto até o início do próximo).
def extrair_texto_produto(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        if 400 <= x0 < 650 and y_inicio - 1 <= y0 < y_fim:
            partes.append(w)
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Reúne todas as informações de uma página e devolve uma lista de registros,
# um para cada combinação de S.I.F. e produto.
def processar_pagina(page, numero_pagina):
    sifs = localizar_sifs(page)
    produtos = localizar_produtos(page)
    datas = localizar_datas(page)
    validades, suspensoes = datas["validades"], datas["suspensoes"]

    # Associa a cada produto as datas que estão praticamente na mesma altura
    # (diferença de até 5 pontos). Havendo mais de uma, usa a mais próxima.
    for produto in produtos:
        candidatas = [d for d in validades if abs(d["y"] - produto["y"]) <= 5]
        if candidatas:
            produto["data_validade"] = min(candidatas, key=lambda d: abs(d["y"] - produto["y"]))["data_validade"]
        candidatas = [d for d in suspensoes if abs(d["y"] - produto["y"]) <= 5]
        if candidatas:
            produto["data_suspensao"] = min(candidatas, key=lambda d: abs(d["y"] - produto["y"]))["data_suspensao"]

    registros = []
    # Percorre cada S.I.F. A área dele vai até o próximo S.I.F. ou, no caso
    # do último, até o limite inferior da página (560).
    for i, registro_sif in enumerate(sifs):
        sif, y_sif = registro_sif["sif"], registro_sif["y"]
        y_proximo_sif = sifs[i + 1]["y"] if i + 1 < len(sifs) else 560
        estabelecimento = extrair_estabelecimento(page, y_sif, y_proximo_sif)
        municipio = extrair_municipio(page, y_sif, y_proximo_sif)
        uf = extrair_uf(page, y_sif, y_proximo_sif)

        # Seleciona os produtos que estão dentro da área deste S.I.F.
        produtos_sif = []
        for j, produto in enumerate(produtos):
            y_produto = produto["y"]
            if y_produto <= y_sif or y_produto >= y_proximo_sif:
                continue
            # O texto do produto termina onde começa o próximo produto
            # ou o próximo S.I.F., o que vier primeiro.
            y_proximo_produto = produtos[j + 1]["y"] if j + 1 < len(produtos) else y_proximo_sif
            y_fim = min(y_proximo_produto, y_proximo_sif)
            texto_produto = extrair_texto_produto(page, y_produto, y_fim)
            if texto_produto:
                produtos_sif.append({
                    "produto": texto_produto,
                    "dt_validade": produto["data_validade"],
                    "dt_suspensao": produto["data_suspensao"]
                })

        # Cria uma linha da futura planilha para cada produto, repetindo os
        # dados do estabelecimento.
        for produto in produtos_sif:
            registros.append({
                "Página": numero_pagina,
                "S.I.F.": sif,
                "Estabelecimento": estabelecimento,
                "UF": uf,
                "Município": municipio,
                "Produto": produto["produto"],
                "Dt. Validade": produto["dt_validade"],
                "Dt. Suspensão": produto["dt_suspensao"]
            })
    return registros


# Instala o navegador Chromium usado pelo Playwright.
# O cache do Streamlit evita que a instalação se repita a cada interação.
@st.cache_resource(show_spinner="Preparando o navegador na primeira execução...")
def preparar_chromium():
    # O ambiente hospedado pode não ter o navegador do Playwright instalado.
    # Esta etapa pode demorar na primeira execução.
    subprocess.run(
        [sys.executable, "-m", "playwright", "install", "chromium"],
        check=True,
        capture_output=True,
        text=True,
        timeout=240
    )
    return True

#Carregar lista de países

# Busca no SIGSIF a lista de países disponíveis.
# O resultado fica em cache por 86400 segundos (24 horas).
@st.cache_data(ttl=86400, show_spinner="Carregando países disponíveis no SIGSIF...")
def carregar_paises_sigsif():

    # Função interna assíncrona que abre o site e lê o campo de países.
    async def consultar_paises():

        async with async_playwright() as p:

            # Abre o navegador em modo invisível (headless).
            browser = await p.chromium.launch(headless=True)

            try:
                page = await browser.new_page()

                # Acessa a página de consulta (espera de até 60 segundos).
                await page.goto(
                    URL_SIGSIF,
                    wait_until="domcontentloaded",
                    timeout=60000
                )

                # Localiza a caixa de seleção de país.
                campo_pais = page.locator(
                    'select[name="p_id_pais"]'
                )

                await campo_pais.wait_for(
                    state="visible",
                    timeout=60000
                )

                # Aguarda até que a lista tenha sido preenchida com opções.
                await page.wait_for_function(
                    """() => {
                        const campo = document.querySelector(
                            'select[name="p_id_pais"]'
                        );
                        return campo && campo.options.length > 1;
                    }""",
                    timeout=60000
                )

                # Lê o nome e o código de cada país, descartando opções vazias.
                opcoes = await campo_pais.locator("option").evaluate_all(
                    """options => options.map(opcao => ({
                        nome: opcao.textContent.trim(),
                        valor: opcao.value
                    })).filter(opcao => opcao.nome && opcao.valor)"""
                )

                return opcoes

            # Fecha o navegador mesmo que ocorra algum erro.
            finally:
                await browser.close()

    # Garante que o navegador está instalado e executa a consulta.
    preparar_chromium()

    return asyncio.run(consultar_paises())


# Acessa o SIGSIF, escolhe o país e a área CARNE, gera o relatório e salva o
# PDF na pasta informada. Retorna o caminho do arquivo e o nome do país.
async def baixar_pdf_sigsif(pais_escolhido, diretorio):

    preparar_chromium()

    async with async_playwright() as p:

        browser = await p.chromium.launch(headless=True)

        try:
            # Cria uma sessão do navegador que permite downloads, com tela
            # de 1920 x 1080.
            context = await browser.new_context(
                accept_downloads=True,
                viewport={"width": 1920, "height": 1080}
            )

            page = await context.new_page()

            print("Acessando SIGSIF...")

            await page.goto(
                URL_SIGSIF,
                wait_until="domcontentloaded",
                timeout=60000
            )

            # Pausa de 5 segundos para a página terminar de carregar.
            await page.wait_for_timeout(5000)

            # ------------------------------------------
            # LOCALIZAR PAÍS
            # ------------------------------------------

            campo_pais = page.locator(
                'select[name="p_id_pais"]'
            )

            await campo_pais.wait_for(
                state="visible",
                timeout=60000
            )

            # Conta as opções da lista (o valor não é usado depois).
            opcoes = campo_pais.locator("option")
            quantidade_opcoes = await opcoes.count()

            # pais_escolhido é um par (nome, código) vindo da interface.
            nome_pais, valor_pais = pais_escolhido

            pais_atual = nome_pais

            print(f"País selecionado: {pais_atual}")

            await campo_pais.select_option(value=valor_pais)

            await page.wait_for_timeout(2000)

            # ------------------------------------------
            # SELECIONAR ÁREA CARNE
            # ------------------------------------------

            campo_area = page.locator(
                'select[name="p_id_area"]'
            )

            await campo_area.wait_for(
                state="visible",
                timeout=60000
            )

            await campo_area.select_option(
                value=VALOR_AREA_CARNE
            )

            await page.wait_for_timeout(2000)

            print("Área CARNE selecionada.")

            # ------------------------------------------
            # PREPARAR CAPTURA DA RESPOSTA PDF
            # ------------------------------------------

           
            # ------------------------------------------
            # MONITORAR RESPOSTAS DO SIGSIF
            # ------------------------------------------

           
            respostas_pdf = []
            diagnosticos_http = []

            # Registra as respostas recebidas do SIGSIF.
            def registrar_resposta(response):

                respostas_pdf.append(response)

                content_type = response.headers.get(
                    "content-type", ""
                )

                content_length = response.headers.get(
                    "content-length", ""
                )

                url_sem_parametros = response.url.split("?")[0]

                diagnostico = (
                    f"Status: {response.status} | "
                    f"Tipo: {content_type} | "
                    f"Tamanho: {content_length} | "
                    f"URL: {url_sem_parametros}"
                )

                diagnosticos_http.append(diagnostico)

                print("RESPOSTA:", diagnostico)

            context.on("response", registrar_resposta)


            # ------------------------------------------
            # CLICAR EM RELATÓRIO E CAPTURAR NOVA ABA
            # ------------------------------------------

            botao_relatorio = page.locator(
                'input[name="consultar"]'
            )

            await botao_relatorio.wait_for(
                state="visible",
                timeout=30000
            )

            print("Solicitando relatório ao SIGSIF...")

            # Prepara a espera pela nova aba antes de clicar, para não
            # perder o momento em que ela é aberta.
            async with page.expect_popup(
                timeout=60000
            ) as popup_info:

                await botao_relatorio.click()

            aba_pdf = await popup_info.value

            print("Nova aba aberta!")

            await aba_pdf.wait_for_load_state(
                "domcontentloaded",
                timeout=60000
            )

            await aba_pdf.wait_for_timeout(3000)

            print("URL do relatório:", aba_pdf.url)

            # ------------------------------------------
            # RECUPERAR CONTEÚDO DO PDF
            # ------------------------------------------

            conteudo_pdf = None

            # Procura o PDF entre as respostas, começando pela mais recente.
            for resposta in reversed(respostas_pdf):

                try:
                    # Só interessam as respostas bem-sucedidas.
                    if resposta.status != 200:
                        continue

                    conteudo = await resposta.body()

                    # Arquivos PDF têm a assinatura "%PDF" no início.
                    if b"%PDF" in conteudo[:2048]:

                        conteudo_pdf = conteudo

                        print("PDF capturado diretamente do navegador!")
                        print("URL:", resposta.url)
                        print("Tamanho:", len(conteudo))

                        break

                except Exception as erro:
                    print("Falha ao ler resposta:", erro)

            # Se nenhum PDF foi encontrado, registra as respostas no log e
            # interrompe o processo com uma mensagem de erro.
           

           
            if conteudo_pdf is None:

                detalhes = "\n".join(
                    diagnosticos_http[-30:]
                )

                # Investiga a resposta que recusou o acesso.
                detalhe_403 = ""

                for resposta in reversed(respostas_pdf):

                    if resposta.status == 403:

                        try:
                            corpo = await resposta.text()

                            # Retira as tags HTML para facilitar a leitura.
                            corpo_limpo = re.sub(
                                r"<[^>]+>",
                                " ",
                                corpo
                            )

                            corpo_limpo = normalizar_texto(
                                corpo_limpo
                            )

                            detalhe_403 = (
                                "\n\nCONTEÚDO DA RESPOSTA HTTP 403:\n"
                                + corpo_limpo[:2000]
                            )

                            # Registra também o redirecionamento, se houver.
                            detalhe_403 += (
                                "\n\nLOCALIZAÇÃO DO REDIRECIONAMENTO: "
                                + resposta.headers.get("location", "Não informado")
                            )

                            break

                        except Exception as erro:
                            detalhe_403 = (
                                "\nNão foi possível ler o conteúdo "
                                "da resposta 403: " + str(erro)
                            )

                raise Exception(
                    "O SIGSIF abriu o relatório, mas o servidor "
                    "não permitiu obter o PDF.\n\n"
                    "DIAGNÓSTICO DAS RESPOSTAS:\n\n"
                    + detalhes
                    + detalhe_403
                )

            
            # ------------------------------------------
            # SALVAR PDF
            # ------------------------------------------

            # Monta o nome do arquivo, trocando por "-" os caracteres que não
            # são permitidos em nomes de arquivos.
            nome_pdf = (
                "MAPA_"
                + re.sub(
                    r'[\\/:*?"<>|]',
                    "-",
                    pais_atual
                )
                + ".pdf"
            )

            caminho_pdf = os.path.join(
                diretorio,
                nome_pdf
            )

            # Grava o conteúdo em modo binário ("wb").
            with open(caminho_pdf, "wb") as arquivo:
                arquivo.write(conteudo_pdf)

            print("PDF recuperado com sucesso!")
            print("Arquivo:", caminho_pdf)
            print(
                "Tamanho:",
                round(len(conteudo_pdf) / 1024, 2),
                "KB"
            )

            return caminho_pdf, pais_atual

        finally:
            await browser.close()


# Lê o PDF página por página, monta a tabela e gera o arquivo Excel.
# Retorna a tabela, o caminho do Excel e o nome do arquivo.
def gerar_excel(caminho_pdf, pais_atual):
    todos_registros = []
    with fitz.open(caminho_pdf) as doc:
        total_paginas = len(doc)
        # Barra de progresso exibida na interface.
        progresso = st.progress(0, text="Processando PDF...")
        for i, page in enumerate(doc, start=1):
            todos_registros.extend(processar_pagina(page, i))
            progresso.progress(i / max(total_paginas, 1), text=f"Processando página {i} de {total_paginas}...")
        progresso.empty()

    # Define a ordem das colunas e cria a tabela (DataFrame).
    colunas = [
        "Página", "S.I.F.", "Estabelecimento", "UF", "Município",
        "Produto", "Dt. Validade", "Dt. Suspensão"
    ]
    df = pd.DataFrame(todos_registros, columns=colunas)
    # Salva o Excel na mesma pasta do PDF, em uma aba chamada "Dados".
    nome_excel = "MAPA_" + re.sub(r'[\\/:*?"<>|]', "-", pais_atual) + "_produtos_autorizados.xlsx"
    caminho_excel = os.path.join(os.path.dirname(caminho_pdf), nome_excel)
    with pd.ExcelWriter(caminho_excel, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Dados", index=False)
    return df, caminho_excel, nome_excel


# ==========================================
# INTERFACE DO APLICATIVO (STREAMLIT)
# ==========================================

# Configura a aba do navegador e exibe o título e a explicação inicial.
st.set_page_config(page_title="Extrator SIGSIF", page_icon="📊", layout="centered")
st.title("📊 Extrator SIGSIF")
st.caption("Consulta de estabelecimentos e produtos autorizados para exportação")

st.markdown(
    "Selecione o país para consultar o SIGSIF. O sistema baixará o relatório PDF, "
    "processará os registros e preparará uma planilha Excel para download."
)

# Lista de países disponibilizada pelo SIGSIF
PAISES = [
    # A lista completa será carregada do SIGSIF
]


# Carrega os países e cria a caixa de seleção com busca.
try:
    lista_paises = carregar_paises_sigsif()

    # Converte cada país em um par (nome, código).
    paises_formatados = [
        (pais["nome"], pais["valor"])
        for pais in lista_paises
    ]

    # Mostra apenas o nome ao usuário; começa sem nenhum país selecionado.
    pais_escolhido = st.selectbox(
        "País de destino",
        options=paises_formatados,
        index=None,
        format_func=lambda pais: pais[0],
        placeholder="Digite para pesquisar um país...",
        help="Selecione o país conforme cadastrado no SIGSIF."
    )

# Se a lista não puder ser carregada, exibe o erro na tela.
except Exception as e:
    st.error(f"Não foi possível carregar os países do SIGSIF: {e}")
    pais_escolhido = None

st.info("Área consultada: CARNE")

# Botão principal: fica desabilitado enquanto nenhum país for escolhido.
# O bloco abaixo só é executado quando o usuário clica nele.
if st.button(
    "🔎 Extrair dados e gerar Excel",
    type="primary",
    use_container_width=True,
    disabled=pais_escolhido is None
):
    # Caixa de status que mostra o andamento ao usuário.
    with st.status("Iniciando extração...", expanded=True) as status:
        try:
            st.write("Acessando o SIGSIF e localizando o país...")

            # Pasta temporária: é apagada automaticamente ao final do bloco.
            with tempfile.TemporaryDirectory() as temp_dir:

                # Etapa 1: baixar o PDF.
                caminho_pdf, pais_atual = asyncio.run(
                    baixar_pdf_sigsif(pais_escolhido, temp_dir)
                )

                st.write(f"Relatório obtido para: **{pais_atual}**")
                st.write("Transformando o PDF em uma planilha Excel...")

                # Etapa 2: transformar o PDF em Excel.
                df, caminho_excel, nome_excel = gerar_excel(
                    caminho_pdf, pais_atual
                )

                # Etapa 3: avisar se não houver dados ou mostrar o resultado.
                if df.empty:
                    st.warning(
                        "O PDF foi processado, mas não há registro de informações."
                    )
                else:
                    st.success(
                        f"Extração concluída: {len(df):,} registros encontrados."
                    )

                    # Prévia com as 30 primeiras linhas.
                    st.dataframe(df.head(30), use_container_width=True)

                    # Lê o Excel para a memória antes que a pasta temporária
                    # seja apagada.
                    with open(caminho_excel, "rb") as f:
                        excel_bytes = f.read()

                    st.download_button(
                        "⬇️ Baixar Excel",
                        data=excel_bytes,
                        file_name=nome_excel,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                status.update(
                    label="Processamento finalizado",
                    state="complete",
                    expanded=False
                )

        # Qualquer erro no processo é exibido ao usuário, com uma orientação.
        except Exception as e:
            status.update(
                label="Não foi possível concluir a extração",
                state="error",
                expanded=True
            )

            st.error(str(e))

            st.info(
                "Se o erro persistir, pode ser uma mudança no SIGSIF, "
                "indisponibilidade do site ou limitação do ambiente de hospedagem."
            )

st.caption("Ferramenta de apoio. Confira os dados extraídos antes de utilizá-los em documentos oficiais.")
