"""
Bot NFS-e sem CEP - Completo (Etapas 1, 2, 3 e Emissão)
Site: https://www.nfse.gov.br/EmissorNacional/DPS/Pessoas

Fluxo:
    Página 1 (Pessoas)  → preenche data, regime, tomador (CPF, tel, email)
    Página 2 (Serviço)  → local da prestação, serviço prestado, NBS
    Página 3 (Valores)  → valor, ISSQN, PIS/COFINS
    Emissão             → clica "Emitir NFS-e" e depois "Nova NFS-e"

Dependências:
    pip install selenium openpyxl webdriver-manager

Como usar:
    1. Certifique-se que o Chrome está instalado
    2. Instale as dependências acima
    3. Faça login manualmente quando solicitado, depois pressione ENTER no terminal
"""

import time
import sys
from datetime import date
from pathlib import Path

import openpyxl
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from webdriver_manager.chrome import ChromeDriverManager

# ─────────────────────────────────────────────
# CONFIGURAÇÕES
# ─────────────────────────────────────────────
EXCEL_PATH       = r"Crie um arquivo Excel com o nome 'arquivo'"
ABA_PLANILHA     = "chame a primeira planilha de 'Planilha1'"
URL_NFSE         = "https://www.nfse.gov.br/EmissorNacional/DPS/Pessoas"
DATA_COMPETENCIA = date.today().strftime("%d/%m/%Y")   # ex.: 27/05/2026

# Colunas da planilha (ordem exata)
# cpf | telefone | email | valor | codigo_1 | mensagem | codigo_2 | cep | logradouro | bairro | numero
COL_CPF        = 1   # A
COL_TELEFONE   = 2   # B
COL_EMAIL      = 3   # C
COL_VALOR      = 4   # D
COL_CODIGO_1   = 5   # E
COL_MENSAGEM   = 6   # F
COL_CODIGO_2   = 7   # G
COL_CEP        = 8   # H
COL_LOGRADOURO = 9   # I
COL_BAIRRO     = 10  # J
COL_NUMERO     = 11  # K

TIMEOUT = 10   # segundos de espera máxima por elemento

MUNICIPIO          = "coloque o nome do seu municipio"   # sempre fixo conforme especificado
DESCRICAO_SERVICO  = "Referente ao serviço prestado."   # mensagem padrão fixa


# ─────────────────────────────────────────────
# LEITURA DA PLANILHA
# ─────────────────────────────────────────────
def carregar_clientes(caminho: str, aba: str) -> list[dict]:
    """Lê todos os clientes da planilha Excel e retorna lista de dicts."""
    caminho_path = Path(caminho)
    if not caminho_path.exists():
        sys.exit(f"❌ Arquivo Excel não encontrado: {caminho}")

    wb = openpyxl.load_workbook(caminho_path, read_only=True, data_only=True)
    if aba not in wb.sheetnames:
        sys.exit(f"❌ Aba '{aba}' não encontrada. Abas disponíveis: {wb.sheetnames}")

    ws = wb[aba]
    clientes = []

    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(row):
            continue

        cpf        = str(row[COL_CPF      - 1] or "").strip()
        telefone   = str(row[COL_TELEFONE - 1] or "").strip()
        email      = str(row[COL_EMAIL    - 1] or "").strip()
        valor      = str(row[COL_VALOR    - 1] or "").strip()
        codigo_1   = str(row[COL_CODIGO_1 - 1] or "").strip()
        mensagem   = str(row[COL_MENSAGEM - 1] or "").strip()
        codigo_2   = str(row[COL_CODIGO_2 - 1] or "").strip()
        cep        = str(row[COL_CEP      - 1] or "").strip()
        logradouro = str(row[COL_LOGRADOURO - 1] or "").strip()
        bairro     = str(row[COL_BAIRRO     - 1] or "").strip()
        numero     = str(row[COL_NUMERO     - 1] or "").strip()
        
        if not cpf:
            print(f"⚠️  Linha {i}: CPF vazio — pulando.")
            continue

        clientes.append({
            "linha":      i,
            "cpf":        cpf,
            "telefone":   telefone,
            "email":      email,
            "valor":      valor,
            "codigo_1":   codigo_1,
            "mensagem":   mensagem,
            "codigo_2":   codigo_2,
            "cep":        cep,
            "logradouro": logradouro,
            "bairro":     bairro,
            "numero":     numero,            
        })

    wb.close()
    print(f"✅ {len(clientes)} cliente(s) carregado(s) da planilha.")
    return clientes


# ─────────────────────────────────────────────
# UTILITÁRIOS SELENIUM
# ─────────────────────────────────────────────
def aguardar_e_limpar(driver, wait, by, selector, timeout=None):
    """Espera elemento ficar clicável, seleciona tudo e limpa antes de digitar."""
    t = timeout or TIMEOUT
    el = WebDriverWait(driver, t).until(EC.element_to_be_clickable((by, selector)))
    el.click()
    el.send_keys(Keys.CONTROL + "a")
    el.send_keys(Keys.DELETE)
    return el


def digitar_devagar(elemento, texto: str, delay: float = 0.05):
    """Digita caractere a caractere (mais confiável em campos com máscara)."""
    for char in str(texto):
        elemento.send_keys(char)
        time.sleep(delay)


def clicar_chosen(driver, chosen_id: str, texto_opcao: str):
    """
    Abre um dropdown jQuery Chosen e clica na opção que contém `texto_opcao`.
    `chosen_id` é o id do container .chosen-container (ex: 'MeuCampo_chosen').
    """
    container = WebDriverWait(driver, TIMEOUT).until(
        EC.element_to_be_clickable((By.ID, chosen_id))
    )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", container)
    time.sleep(0.3)
    container.click()
    time.sleep(0.8)

    opcoes = driver.find_elements(
        By.CSS_SELECTOR, f"#{chosen_id} ul.chosen-results li"
    )
    for opcao in opcoes:
        if texto_opcao.lower() in opcao.text.lower():
            opcao.click()
            print(f"     ✓ Chosen selecionado: {opcao.text[:80]}")
            return

    # Fallback: primeira opção não vazia
    for opcao in opcoes:
        if opcao.text.strip() and opcao.text.strip().lower() != "selecione...":
            opcao.click()
            print(f"     ⚠️  Opção exata não encontrada; selecionado: {opcao.text[:80]}")
            return

    print(f"     ❌ Nenhuma opção encontrada para '{texto_opcao}' em #{chosen_id}")


def clicar_select2(driver, container_data_id: str, texto_busca: str):
    """
    Interage com um campo Select2.
    `container_data_id` é o valor do atributo data-select2-id do container
    (ex: 'select2-data-LocalPrestacao_CodigoMunicipioPrestacao').
    """
    # Clica no container para abrir
    container = WebDriverWait(driver, TIMEOUT).until(
        EC.element_to_be_clickable(
            (By.CSS_SELECTOR, f"[data-select2-id='{container_data_id}']")
        )
    )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", container)
    time.sleep(0.3)
    container.click()
    time.sleep(0.8)

    # Digita no campo de busca que aparece
    campo_busca = WebDriverWait(driver, TIMEOUT).until(
        EC.visibility_of_element_located(
            (By.CSS_SELECTOR, ".select2-search__field, .select2-search input")
        )
    )
    campo_busca.send_keys(texto_busca)
    time.sleep(1.5)  # aguarda resultados carregarem

    # Clica na primeira opção da lista
    opcao = WebDriverWait(driver, TIMEOUT).until(
        EC.element_to_be_clickable(
            (By.CSS_SELECTOR, ".select2-results__option--highlighted, .select2-results__option")
        )
    )
    opcao.click()
    print(f"     ✓ Select2 selecionado: {opcao.text[:80]}")


def clicar_radio_por_label(driver, texto_label: str, contexto_css: str = ""):
    """
    Clica no radio button cujo label contém `texto_label`.
    `contexto_css` restringe a busca a um container específico (opcional).
    """
    prefixo = f"{contexto_css} " if contexto_css else ""
    try:
        label = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 f"//{('//'.join(contexto_css.split()) + '//' if contexto_css else '')}"
                 f"label[normalize-space()='{texto_label}' "
                 f"or contains(normalize-space(),'{texto_label}')]"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", label)
        time.sleep(0.3)
        label.click()
        print(f"     ✓ Radio '{texto_label}' clicado.")
    except Exception:
        # Fallback: encontra todos os radiobuttons e tenta pelo label associado
        radios = driver.find_elements(By.XPATH, "//input[@type='radio']")
        for r in radios:
            rid = r.get_attribute("id") or ""
            try:
                lbl = driver.find_element(By.XPATH, f"//label[@for='{rid}']")
                if texto_label.lower() in lbl.text.lower():
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", r)
                    time.sleep(0.2)
                    r.click()
                    print(f"     ✓ Radio '{texto_label}' clicado (fallback).")
                    return
            except Exception:
                continue
        print(f"     ❌ Radio '{texto_label}' não encontrado.")


def clicar_botao_avancar(driver):
    """
    Clica no botão Avançar (submit).
    HTML: <button type="submit" class="btn btn-lg btn-primary direita has-spin">
    """
    print("  [→] Clicando em 'Avançar'...")
    try:
        btn = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "button[type='submit'].btn-primary.direita")
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        time.sleep(0.3)
        btn.click()
        print("     ✓ 'Avançar' clicado. Aguardando próxima página...")
        time.sleep(3)
    except Exception as e:
        print(f"     ❌ Botão 'Avançar' não encontrado: {e}")


# ─────────────────────────────────────────────
# ETAPA 1 — PÁGINA "PESSOAS"
# ─────────────────────────────────────────────
def preencher_pagina1(driver, wait, cliente: dict):
    """Preenche a primeira página: data, regime, tomador (CPF/tel/email)."""

    print(f"\n{'='*60}")
    print(f"  ETAPA 1 — PESSOAS | Linha {cliente['linha']} | CPF: {cliente['cpf']}")
    print(f"{'='*60}")

    # ── 1. Data de Competência ──────────────────────────────────
    print("  [1/7] Preenchendo Data de Competência...")
    campo_data = aguardar_e_limpar(driver, wait, By.ID, "DataCompetencia")
    digitar_devagar(campo_data, DATA_COMPETENCIA)
    campo_data.send_keys(Keys.TAB)
    time.sleep(3)
    print(f"     ✓ Data inserida: {DATA_COMPETENCIA}")

    # ── 2. Regime de Apuração (Simples Nacional) — Chosen ───────
    print("  [2/7] Selecionando Regime de Apuração (Simples Nacional)...")
    TEXTO_REGIME = "Regime de apuração dos tributos federais e municipal pelo Simples Nacional"
    try:
        clicar_chosen(
            driver,
            "SimplesNacional_RegimeApuracaoTributosSN_chosen",
            TEXTO_REGIME
        )
    except Exception as e:
        print(f"     ❌ Erro ao selecionar Regime de Apuração: {e}")
    time.sleep(1)

    # ── 3. Tomador do Serviço — Brasil ──────────────────────────
    print("  [3/7] Selecionando 'Brasil' no Tomador do Serviço...")
    try:
        radio_brasil = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//input[@type='radio' and @value='Brasil']"
                 " | //label[normalize-space()='Brasil']"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", radio_brasil)
        time.sleep(0.5)
        radio_brasil.click()
        time.sleep(1.5)
        print("     ✓ 'Brasil' selecionado.")
    except Exception:
        radios = driver.find_elements(By.XPATH, "//input[@type='radio']")
        for r in radios:
            try:
                lbl = driver.find_element(By.XPATH, f"//label[@for='{r.get_attribute('id')}']")
                if "brasil" in lbl.text.lower():
                    r.click()
                    print("     ✓ 'Brasil' selecionado (fallback).")
                    break
            except Exception:
                pass

    # ── 4. CPF ──────────────────────────────────────────────────
    print(f"  [4/7] Inserindo CPF: {cliente['cpf']}...")
    campo_cpf = aguardar_e_limpar(driver, wait, By.ID, "Tomador_Inscricao")
    cpf_limpo = ''.join(filter(str.isdigit, cliente['cpf']))
    digitar_devagar(campo_cpf, cpf_limpo)
    campo_cpf.send_keys(Keys.TAB)
    time.sleep(2)
    print("     ✓ CPF inserido.")

    # ── 5. Telefone e E-mail ─────────────────────────────────────
    print("  [5/7] Preenchendo Telefone e E-mail...")
    if cliente["telefone"]:
        try:
            campo_tel = aguardar_e_limpar(
                driver, wait, By.XPATH,
                "//input[@id='Tomador_Telefone' or @name='Tomador.Telefone'"
                " or @id='Telefone' or @name='Telefone']"
            )
            tel_limpo = ''.join(filter(str.isdigit, cliente["telefone"]))
            digitar_devagar(campo_tel, tel_limpo)
            print(f"     ✓ Telefone: {cliente['telefone']}")
        except Exception as e:
            print(f"     ⚠️  Campo Telefone não encontrado: {e}")

    if cliente["email"]:
        try:
            campo_email = aguardar_e_limpar(
                driver, wait, By.XPATH,
                "//input[@id='Tomador_Email' or @name='Tomador.Email'"
                " or @id='Email' or @name='Email' or @type='email']"
            )
            campo_email.send_keys(cliente["email"])
            print(f"     ✓ E-mail: {cliente['email']}")
        except Exception as e:
            print(f"     ⚠️  Campo E-mail não encontrado: {e}")

    # ── Endereço ──────────────────────────────────────────────────
    if cliente["cep"]:
        print(" [6/7] Preenchendo endereço")
        
        # 6a. Marca o checkbox "Informar endereço"
        # HTML: <input name="Tomador.InformarEndereco" type="checkbox" value="true">
        # O checkbox usa estilo customizado — é necessário clicar no <label> pai.
        print("     [6a] Clicando em 'Informar endereço'...")
        try:
            checkbox_endereco = WebDriverWait(driver, TIMEOUT).until(
                EC.presence_of_element_located(
                    (By.XPATH,
                     "//input[@name='Tomador.InformarEndereco' and @type='checkbox']"
                    )
                )
            )
            # Clica no label pai (o estilo customizado oculta o input real)
            label_endereco = driver.find_element(
                By.XPATH,
                "//input[@name='Tomador.InformarEndereco' and @type='checkbox']/ancestor::label"
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", label_endereco)
            time.sleep(0.3)

            # Só clica se ainda não estiver marcado
            if not checkbox_endereco.is_selected():
                label_endereco.click()
                time.sleep(1.5)   # aguarda o bloco de endereço aparecer

            print("     ✓ 'Informar endereço' marcado.")
        except Exception as e:
            print(f"     ❌ Erro ao clicar em 'Informar endereço': {e}")

        # 6b. CEP
        # HTML: <input id="Tomador_EnderecoNacional_CEP" name="Tomador.EnderecoNacional.CEP"
        #        type="text" maxlength="10">
        print(f"     [6b] Inserindo CEP: {cliente['cep']}...")
        try:
            campo_cep = aguardar_e_limpar(
                driver, wait, By.ID, "Tomador_EnderecoNacional_CEP"
            )
            cep_limpo = ''.join(filter(str.isdigit, cliente["cep"]))
            digitar_devagar(campo_cep, cep_limpo)
            print(f"     ✓ CEP inserido: {cliente['cep']}")
        except Exception as e:
            print(f"     ❌ Erro ao inserir CEP: {e}")

        # 6c. Botão pesquisar CEP
        # HTML: <button id="btn_Tomador_EnderecoNacional_CEP" type="button"
        #        class="btn btn-lg btn-default">
        print("     [6c] Clicando em 'Pesquisar CEP'...")
        try:
            btn_cep = WebDriverWait(driver, TIMEOUT).until(
                EC.element_to_be_clickable(
                    (By.ID, "btn_Tomador_EnderecoNacional_CEP")
                )
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn_cep)
            time.sleep(0.3)
            btn_cep.click()
            print("     ✓ 'Pesquisar CEP' clicado. Aguardando retorno da consulta...")
            time.sleep(5)   # aguarda o preenchimento automático pelo serviço de CEP
        except Exception as e:
            print(f"     ❌ Erro ao clicar em 'Pesquisar CEP': {e}")

        # 6d. Bairro
        # HTML: <input id="Tomador_EnderecoNacional_Bairro" name="Tomador.EnderecoNacional.Bairro"
        #        type="text" maxlength="60">
        print(f"     [6d] Inserindo Bairro: {cliente['bairro']}...")
        try:
            campo_bairro = aguardar_e_limpar(
                driver, wait, By.ID, "Tomador_EnderecoNacional_Bairro"
            )
            campo_bairro.send_keys(Keys.CONTROL + "a")
            campo_bairro.send_keys(Keys.DELETE)
            campo_bairro.send_keys(cliente["bairro"])
            print(f"     ✓ Bairro inserido: {cliente['bairro']}")
        except Exception as e:
            print(f"     ❌ Erro ao inserir Bairro: {e}")
            
        # 6e. Logradouro
        # HTML: <input id="Tomador_EnderecoNacional_Logradouro"
        #        name="Tomador.EnderecoNacional.Logradouro" type="text" maxlength="255">
        print(f"     [6e] Inserindo Logradouro: {cliente['logradouro']}...")
        try:
            campo_logradouro = aguardar_e_limpar(
                driver, wait, By.ID, "Tomador_EnderecoNacional_Logradouro"
            )
            campo_logradouro.send_keys(Keys.CONTROL + "a")
            campo_logradouro.send_keys(Keys.DELETE)
            campo_logradouro.send_keys(cliente["logradouro"])
            print(f"     ✓ Logradouro inserido: {cliente['logradouro']}")
        except Exception as e:
            print(f"     ❌ Erro ao inserir Logradouro: {e}")

        # 6f. Número
        # HTML: <input id="Tomador_EnderecoNacional_Numero"
        #        name="Tomador.EnderecoNacional.Numero" type="text" maxlength="60">
        print(f"     [6f] Inserindo Número: {cliente['numero']}...")
        try:
            campo_numero = aguardar_e_limpar(
                driver, wait, By.ID, "Tomador_EnderecoNacional_Numero"
            )
            campo_numero.send_keys(Keys.CONTROL + "a")
            campo_numero.send_keys(Keys.DELETE)
            campo_numero.send_keys(cliente["numero"])
            print(f"     ✓ Número inserido: {cliente['numero']}")
        except Exception as e:
            print(f"     ❌ Erro ao inserir Número: {e}")

    else:
        print("  [6/7] CEP não informado — endereço ignorado.")
    
    # ── Avançar ──────────────────────────────────────────────────
    clicar_botao_avancar(driver)


# ─────────────────────────────────────────────
# ETAPA 2 — PÁGINA "SERVIÇO"
# ─────────────────────────────────────────────
def preencher_pagina2(driver, wait, cliente: dict):
    """
    Preenche a segunda página:
      - Local da Prestação → Município = Ananindeua
      - Serviço Prestado   → codigo_1 (Select2) + radio "Não" + Descrição (mensagem)
      - Item da NBS        → codigo_2 (Chosen)
      - Avançar
    """

    print(f"\n{'='*60}")
    print(f"  ETAPA 2 — SERVIÇO | Linha {cliente['linha']} | CPF: {cliente['cpf']}")
    print(f"{'='*60}")

    # ── 1. LOCAL DA PRESTAÇÃO — Município (Select2) ──────────────
    # O data-select2-id do container é gerado dinamicamente (ex: "select2-data-1-h8n6"),
    # portanto não pode ser usado como seletor fixo.
    # Estratégia correta:
    #   1. Aguarda o <select> original (id fixo) estar presente na página
    #   2. Localiza o container Select2 irmão via XPath (span que segue o select)
    #   3. Clica no container para abrir o dropdown
    #   4. Digita no campo de busca que aparece (mínimo 3 caracteres exigido pelo site)
    #   5. Aguarda os resultados e clica na primeira opção
    print(f"  [1/4] Selecionando Município: {MUNICIPIO}...")
    try:
        # Aguarda o <select> original estar presente (garante que a página carregou)
        WebDriverWait(driver, TIMEOUT).until(
            EC.presence_of_element_located(
                (By.ID, "LocalPrestacao_CodigoMunicipioPrestacao")
            )
        )

        # O container Select2 visível é um <span> imediatamente após o <select> oculto.
        # Usamos XPath para encontrá-lo de forma robusta, sem depender do id dinâmico.
        container_municipio = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//select[@id='LocalPrestacao_CodigoMunicipioPrestacao']"
                 "/following-sibling::span[contains(@class,'select2-container')]"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", container_municipio)
        time.sleep(0.3)
        container_municipio.click()
        time.sleep(0.8)

        # Campo de busca que abre dentro do dropdown
        campo_busca = WebDriverWait(driver, TIMEOUT).until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR,
                 ".select2-dropdown .select2-search__field"
                 ", .select2-dropdown input[type='search']"
                )
            )
        )
        # O site exige mínimo 3 caracteres — "Ana" já dispara a busca
        campo_busca.send_keys(MUNICIPIO[:3])
        time.sleep(0.5)
        campo_busca.send_keys(MUNICIPIO[3:])
        time.sleep(2)  # aguarda o site retornar os resultados

        # Clica na primeira opção disponível (Ananindeua/PA)
        primeira_opcao = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR,
                 ".select2-results__option:not(.select2-results__message)"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", primeira_opcao)
        primeira_opcao.click()
        print(f"     ✓ Município selecionado: {primeira_opcao.text[:60]}")

    except Exception as e:
        print(f"     ❌ Erro ao selecionar Município: {e}")

    time.sleep(1)

    # ── 2. SERVIÇO PRESTADO — Código de Tributação (Select2) ────
    # Mesma abordagem do Município: id do container é dinâmico,
    # por isso localizamos o <span> Select2 via XPath a partir do <select> original.
    print(f"  [2/4] Inserindo Código de Tributação Nacional (codigo_1): {cliente['codigo_1']}...")
    try:
        WebDriverWait(driver, TIMEOUT).until(
            EC.presence_of_element_located(
                (By.ID, "ServicoPrestado_CodigoTributacaoNacional")
            )
        )
        container_codigo = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//select[@id='ServicoPrestado_CodigoTributacaoNacional']"
                 "/following-sibling::span[contains(@class,'select2-container')]"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", container_codigo)
        time.sleep(0.3)
        container_codigo.click()
        time.sleep(0.8)

        campo_busca = WebDriverWait(driver, TIMEOUT).until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR,
                 ".select2-dropdown .select2-search__field"
                 ", .select2-dropdown input[type='search']"
                )
            )
        )
        campo_busca.send_keys(cliente["codigo_1"])
        time.sleep(2)  # aguarda resultado

        primeira_opcao = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR,
                 ".select2-results__option:not(.select2-results__message)"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", primeira_opcao)
        primeira_opcao.click()
        print(f"     ✓ Código de Tributação selecionado: {primeira_opcao.text[:80]}")

    except Exception as e:
        print(f"     ❌ Erro ao selecionar Código de Tributação: {e}")

    time.sleep(1)

    # ── 3. Radio "Não" — imunidade/exportação/não incidência ────
    print("  [3/4] Selecionando 'Não' em imunidade/exportação/não incidência...")
    try:
        # Dentro de div.radio-options, o primeiro radiobutton é "Não"
        radio_nao = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//div[@class='radio-options']//div[@class='radiobutton '][1]//input[@type='radio']"
                 " | //div[@class='radio-options']//div[contains(@class,'radiobutton')][1]//input[@type='radio']"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", radio_nao)
        time.sleep(0.3)
        radio_nao.click()
        print("     ✓ 'Não' selecionado.")
    except Exception:
        # Fallback por label
        clicar_radio_por_label(driver, "Não")
    time.sleep(1)

    # ── 4. Descrição do Serviço (mensagem padrão fixa) ──────────
    # HTML: <textarea id="ServicoPrestado_Descricao" name="ServicoPrestado.Descricao"
    #        maxlength="2000" rows="8">
    print(f"  [4/4] Preenchendo Descrição do Serviço: '{DESCRICAO_SERVICO}'...")
    try:
        campo_descricao = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.ID, "ServicoPrestado_Descricao")
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", campo_descricao)
        campo_descricao.click()
        campo_descricao.send_keys(Keys.CONTROL + "a")
        campo_descricao.send_keys(Keys.DELETE)
        campo_descricao.send_keys(DESCRICAO_SERVICO)
        print(f"     ✓ Descrição inserida.")
    except Exception as e:
        print(f"     ❌ Erro ao preencher Descrição: {e}")

    time.sleep(1)

    # ── 5. Item da NBS (codigo_2) — Chosen ───────────────────────
    print(f"  [5/5] Selecionando Item NBS (codigo_2): {cliente['codigo_2']}...")
    # HTML: <select id="ServicoPrestado_CodigoNBS" class="form-control form-chosen">
    # Container Chosen: title="ServicoPrestado_CodigoNBS_chosen"
    try:
        clicar_chosen(
            driver,
            "ServicoPrestado_CodigoNBS_chosen",
            cliente["codigo_2"]
        )
    except Exception as e:
        print(f"     ❌ Erro ao selecionar Item NBS: {e}")

    time.sleep(1)

    # ── Avançar ──────────────────────────────────────────────────
    clicar_botao_avancar(driver)


# ─────────────────────────────────────────────
# ETAPA 3 — PÁGINA "VALORES"
# ─────────────────────────────────────────────
def preencher_pagina3(driver, wait, cliente: dict):
    """
    Preenche a terceira página:
      - Valor do Serviço
      - Retenção ISSQN → Não
      - PIS/COFINS Situação Tributária → 00 – Nenhum (Chosen)
      - Tipo de Retenção PIS/COFINS/CSLL → PIS/COFINS/CSLL Não Retidos (Chosen)
      - Avançar
    """

    print(f"\n{'='*60}")
    print(f"  ETAPA 3 — VALORES | Linha {cliente['linha']} | CPF: {cliente['cpf']}")
    print(f"{'='*60}")

    # ── 1. Valor do Serviço ──────────────────────────────────────
    # HTML: <input id="Valores_ValorServico" name="Valores.ValorServico"
    #        class="form-control monetario sem-borda-esquerda aceita-zero" type="text">
    #
    # O campo monetário interpreta os dois últimos dígitos como centavos.
    # Exemplos do que o site espera:
    #   160,00  → R$ 160,00  ✓
    #   160     → R$   1,60  ✗  (errado — trata "00" implícito como centavos)
    # Solução: normalizar o valor da planilha sempre para o formato "NNN,CC":
    #   "160"      → "160,00"
    #   "160,00"   → "160,00"
    #   "160.00"   → "160,00"
    #   "1.600,00" → "1600,00"  (remove ponto de milhar)
    print(f"  [1/4] Inserindo Valor do Serviço: {cliente['valor']}...")
    try:
        # --- Normalização do valor ---
        v = cliente["valor"].strip()
        v = v.replace("R$", "").replace(" ", "")   # remove prefixo R$

        if "," in v and "." in v:
            # Formato "1.600,00" — ponto é milhar, vírgula é decimal
            v = v.replace(".", "").replace(",", ".")
        elif "," in v:
            # Formato "160,00" ou "1,60" — vírgula é decimal
            v = v.replace(",", ".")
        # Agora v está em formato float-string, ex: "160.00" ou "160"

        try:
            numero = float(v)
        except ValueError:
            numero = 0.0
            print(f"     ⚠️  Valor inválido '{cliente['valor']}', usando 0,00")

        # Formata com 2 casas decimais e troca ponto por vírgula para o campo
        valor_formatado = f"{numero:.2f}".replace(".", ",")
        # ------------------------------------

        campo_valor = aguardar_e_limpar(driver, wait, By.ID, "Valores_ValorServico")
        digitar_devagar(campo_valor, valor_formatado)
        campo_valor.send_keys(Keys.TAB)
        time.sleep(1)
        print(f"     ✓ Valor inserido: R$ {valor_formatado}")
    except Exception as e:
        print(f"     ❌ Erro ao inserir Valor: {e}")

    # ── 2. Retenção ISSQN → Não ──────────────────────────────────
    # O radio usa estilo customizado: o <input> fica oculto dentro de um <label>
    # e o elemento visual clicável é <i class="cr-icon"> dentro desse label.
    # Clicar direto no <input> não funciona — é preciso clicar no <label> pai.
    #
    # HTML:
    #   <label>
    #     <input id="ISSQN_HaRetencao" name="ISSQN.HaRetencao" type="radio" value="0">
    #     "Não"
    #     <span class="cr"><i class="cr-icon"></i></span>
    #   </label>
    print("  [2/4] Selecionando 'Não' em Retenção do ISSQN...")
    try:
        label_nao_issqn = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//input[@id='ISSQN_HaRetencao' and @value='0']/parent::label"
                 " | "
                 "//input[@name='ISSQN.HaRetencao' and @value='0']/parent::label"
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", label_nao_issqn)
        time.sleep(0.3)
        label_nao_issqn.click()
        print("     ✓ 'Não' (ISSQN) selecionado.")
    except Exception as e:
        print(f"     ❌ Erro ao selecionar 'Não' no ISSQN: {e}")

    time.sleep(1)

    # ── 3. PIS/COFINS Situação Tributária → "00 – Nenhum" (Chosen)
    # HTML select id: "TributacaoFederal_PISCofins_SituacaoTributaria"
    # Chosen id:      "TributacaoFederal_PISCofins_SituacaoTributaria_chosen"
    print("  [3/4] Selecionando Situação Tributária PIS/COFINS → '00 - Nenhum'...")
    try:
        clicar_chosen(
            driver,
            "TributacaoFederal_PISCofins_SituacaoTributaria_chosen",
            "00 - Nenhum"
        )
    except Exception as e:
        print(f"     ❌ Erro ao selecionar Situação Tributária PIS/COFINS: {e}")

    time.sleep(1)

    # ── 4. Tipo de Retenção PIS/COFINS/CSLL → "PIS/COFINS/CSLL Não Retidos" (Chosen)
    # HTML select id: "TributacaoFederal_PISCofins_TipoRetencao"
    # Chosen id:      "TributacaoFederal_PISCofins_TipoRetencao_chosen"
    # value="0"  →    "PIS/COFINS/CSLL Não Retidos"
    print("  [4/4] Selecionando Tipo de Retenção PIS/COFINS/CSLL → 'Não Retidos'...")
    try:
        clicar_chosen(
            driver,
            "TributacaoFederal_PISCofins_TipoRetencao_chosen",
            "PIS/COFINS/CSLL Não Retidos"
        )
    except Exception as e:
        print(f"     ❌ Erro ao selecionar Tipo de Retenção: {e}")

    time.sleep(1)

    # ── Avançar ──────────────────────────────────────────────────
    clicar_botao_avancar(driver)


# ─────────────────────────────────────────────
# ETAPA 4 — EMISSÃO DA NOTA
# ─────────────────────────────────────────────
def emitir_nota(driver, wait):
    """
    Clica em 'Emitir NFS-e' e depois em 'Nova NFS-e' para reiniciar o fluxo.

    HTML Emitir:   <a id="btnProsseguir" class="btn btn-lg btn-primary direita">
    HTML Nova:     <a id="btnNovaNFSe"   class="btn btn-lg btn-info">
    """

    print(f"\n{'='*60}")
    print(f"  ETAPA 4 — EMISSÃO")
    print(f"{'='*60}")

    # ── Emitir NFS-e ─────────────────────────────────────────────
    print("  [1/2] Clicando em 'Emitir NFS-e'...")
    try:
        btn_emitir = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "btnProsseguir"))
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn_emitir)
        time.sleep(0.3)
        btn_emitir.click()
        print("     ✓ 'Emitir NFS-e' clicado. Aguardando confirmação...")
        time.sleep(5)  # aguarda processamento da emissão
    except Exception as e:
        print(f"     ❌ Botão 'Emitir NFS-e' não encontrado: {e}")

    # ── Nova NFS-e ────────────────────────────────────────────────
    print("  [2/2] Clicando em 'Nova NFS-e' para retornar ao início...")
    try:
        btn_nova = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "btnNovaNFSe"))
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn_nova)
        time.sleep(0.3)
        btn_nova.click()
        print("     ✓ 'Nova NFS-e' clicado. Retornando à página inicial...")
        time.sleep(3)
    except Exception as e:
        print(f"     ❌ Botão 'Nova NFS-e' não encontrado: {e}")
        # Fallback: navega diretamente para a URL inicial
        driver.get(URL_NFSE)
        time.sleep(2)


# ─────────────────────────────────────────────
# INICIALIZAÇÃO DO DRIVER
# ─────────────────────────────────────────────
def iniciar_driver() -> webdriver.Chrome:
    """Cria e retorna uma instância do Chrome."""
    opts = Options()
    opts.add_experimental_option("detach", True)
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-blink-features=AutomationControlled")

    service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=opts)

# ─────────────────────────────────────────────
# FLUXO PRINCIPAL
# ─────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  BOT NFS-e COMPLETO — Etapas 1, 2, 3 e Emissão")
    print("=" * 60)

    # 1. Carrega clientes
    clientes = carregar_clientes(EXCEL_PATH, ABA_PLANILHA)
    if not clientes:
        sys.exit("❌ Nenhum cliente encontrado na planilha.")

    # 2. Abre navegador
    print("\n🌐 Abrindo Chrome...")
    driver = iniciar_driver()
    wait = WebDriverWait(driver, TIMEOUT)

    # 3. Abre o site
    driver.get(URL_NFSE)
    print(f"   Página aberta: {URL_NFSE}")

    # 4. Aguarda login manual
    print("\n⚠️  AÇÃO NECESSÁRIA:")
    print("   Faça login no site NFS-e no Chrome que acabou de abrir.")
    print("   Após estar na página do formulário, volte aqui e pressione ENTER.")
    input("   Pressione ENTER quando estiver pronto para iniciar...\n")

    if "Pessoas" not in driver.current_url:
        driver.get(URL_NFSE)
        time.sleep(2)

    # 5. Processa cada cliente
    total  = len(clientes)
    sucesso = 0
    falha   = 0

    for i, cliente in enumerate(clientes, start=1):
        print(f"\n{'#'*60}")
        print(f"  CLIENTE {i}/{total} — Linha {cliente['linha']} | CPF: {cliente['cpf']}")
        print(f"{'#'*60}")

        try:
            preencher_pagina1(driver, wait, cliente)   # Pessoas
            preencher_pagina2(driver, wait, cliente)   # Serviço
            preencher_pagina3(driver, wait, cliente)   # Valores
            emitir_nota(driver, wait)                  # Emissão + Nova NFS-e
            sucesso += 1
            print(f"\n  ✅ Cliente {i}/{total} emitido com sucesso!")

        except Exception as e:
            print(f"\n  ❌ Erro inesperado no cliente {cliente['cpf']}: {e}")
            falha += 1
            resposta = input("  Continuar para o próximo? [ENTER = sim / q = sair]: ")
            if resposta.strip().lower() == "q":
                break
            # Tenta retornar à página inicial
            try:
                driver.get(URL_NFSE)
                time.sleep(2)
            except Exception:
                pass

        # Pausa entre clientes (exceto após o último)
        if i < total and sucesso + falha == i:
            # Pequena pausa para garantir que o site voltou ao início
            time.sleep(2)

    # 6. Resumo final
    print(f"\n{'='*60}")
    print(f"  RESUMO FINAL")
    print(f"  Total processados : {sucesso + falha}")
    print(f"  ✅ Sucesso         : {sucesso}")
    print(f"  ❌ Falha           : {falha}")
    print(f"{'='*60}")
    print("\nBot finalizado. O Chrome permanece aberto para verificação.")


if __name__ == "__main__":
    main()
