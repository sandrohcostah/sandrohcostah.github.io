import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import NoSuchElementException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
import os

# Configurações do Selenium
chrome_options = Options()
# chrome_options.add_argument("--headless")  # Desative o headless para depuração
# chrome_options.add_argument("--disable-blink-features=AutomationControlled")
chrome_options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36")
chrome_options.add_argument("--disable-gpu")
# chrome_options.add_argument("--window-size=1920,1080")

# Inicializar o WebDriver
driver = webdriver.Chrome(options=chrome_options)

# URL da página inicial
url = "https://www.olx.com.br/imoveis/venda/estado-sc/florianopolis-e-regiao/grande-florianopolis"
#url = "https://www.olx.com.br/imoveis/venda/estado-sc/florianopolis-e-regiao/grande-florianopolis?o=98"

# Caminho do arquivo Excel
excel_path = "imoveis_sc.xlsx"

# Verificar se o arquivo Excel já existe
if os.path.exists(excel_path):
    # Carregar o arquivo Excel existente
    df_existente = pd.read_excel(excel_path)
    links_existentes = df_existente["Link"].tolist()  # Lista de links já salvos
else:
    # Criar um DataFrame vazio se o arquivo não existir
    df_existente = pd.DataFrame(columns=[
        "Link", "Título", "Preço", "Quartos", "Metros Quadrados", "Garagem", "Banheiros", "Cidade", "Bairro"
    ])
    links_existentes = []

# Função para salvar os dados no Excel
def salvar_no_excel(novos_dados):
    # Carregar o arquivo Excel existente
    if os.path.exists(excel_path):
        df_existente = pd.read_excel(excel_path)
    else:
        df_existente = pd.DataFrame(columns=[
            "Link", "Título", "Preço", "Quartos", "Metros Quadrados", "Garagem", "Banheiros", "Cidade", "Bairro"
        ])

    # Adicionar novos dados ao DataFrame existente
    df_novos = pd.DataFrame([novos_dados])  # Converter o dicionário em DataFrame
    df_final = pd.concat([df_existente, df_novos], ignore_index=True)

    # Salvar o DataFrame atualizado no arquivo Excel
    df_final.to_excel(excel_path, index=False)

# Função para extrair os dados de um anúncio
def extrair_dados_anuncio(anuncio):
    try:
        # Link do anúncio
        link = anuncio.find_element(By.TAG_NAME, "a").get_attribute("href")

        # Verificar se o link já está no arquivo Excel
        if link in links_existentes:
            print(f"Link já existe: {link}")
            return  # Pular para o próximo anúncio

        # Título do anúncio
        titulo = anuncio.find_element(By.TAG_NAME, "h2").text

        # Preço do imóvel
        try:
            preco = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__price").text
        except NoSuchElementException:
            preco = "Preço não disponível"

        # Detalhes do imóvel (quartos, metros quadrados, etc.)
        try:
            # Captura o valor de "quartos"
            quartos_elemento = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__labels-item span[aria-label*='quarto']")
            quartos = quartos_elemento.text
        except NoSuchElementException:
            quartos = "Quartos não disponíveis"

        # Localização (cidade e bairro)
        try:
            localizacao = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__location").text
        except NoSuchElementException:
            localizacao = "Localização não disponível"

        # Extrair outras informações (metros quadrados, garagem, banheiros, etc.)
        metros_quadrados = None
        garagem = None
        banheiros = None
        cidade = None
        bairro = None

        # Exemplo de como extrair outras informações (ajuste conforme necessário)
        try:
            metros_quadrados_elemento = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__labels-item span[aria-label*='metros quadrados']")
            metros_quadrados = metros_quadrados_elemento.text
        except NoSuchElementException:
            pass

        try:
            garagem_elemento = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__labels-item span[aria-label*='garagem']")
            garagem = garagem_elemento.text
        except NoSuchElementException:
            pass

        try:
            banheiros_elemento = anuncio.find_element(By.CSS_SELECTOR, ".olx-ad-card__labels-item span[aria-label*='banheiro']")
            banheiros = banheiros_elemento.text
        except NoSuchElementException:
            pass

        # Extrair cidade e bairro
        localizacao = localizacao.strip()  # Remove espaços extras de ambos os lados
        localizacao = localizacao.encode('utf-8').decode('utf-8')
        if "," in localizacao:
            cidade, bairro = localizacao.split(", ", 1)
            bairro = bairro.split("\n", 1)[0]  # Remover a quebra de linha
        if cidade == None:
            cidade = localizacao

        # Dados do anúncio
        dados_anuncio = {
            "Link": link,
            "Título": titulo,
            "Preço": preco,
            "Quartos": quartos,
            "Metros Quadrados": metros_quadrados,
            "Garagem": garagem,
            "Banheiros": banheiros,
            "Cidade": cidade,
            "Bairro": bairro
        }

        # Adicionar o link à lista de links existentes
        links_existentes.append(link)

        # Salvar os dados no Excel
        salvar_no_excel(dados_anuncio)
        print(f"Dados salvos para o anúncio: {titulo}")

    except Exception as e:
        print(f"Erro ao extrair dados do anúncio: {e}")

# Função para navegar pelas páginas
def navegar_paginas():
    driver.get(url)
    time.sleep(10)  # Esperar a página carregar

    while True:
        # Extrair anúncios da página atual
        anuncios = driver.find_elements(By.CSS_SELECTOR, ".olx-ad-card")
        for anuncio in anuncios:
            extrair_dados_anuncio(anuncio)

        # Verificar se há uma próxima página
        try:
            botao_proxima_pagina = driver.find_element(By.XPATH, "//a[contains(text(), 'Próxima')]")
            # Rolar a página até o botão
            actions = ActionChains(driver)
            actions.move_to_element(botao_proxima_pagina).perform()
            # Esperar até que o botão esteja clicável
            WebDriverWait(driver, 10).until(EC.element_to_be_clickable(botao_proxima_pagina)).click()
            time.sleep(10)  # Esperar a próxima página carregar
        except NoSuchElementException:
            break

# Executar a função para navegar pelas páginas
navegar_paginas()

# Fechar o navegador
driver.quit()

print("Processo concluído. Dados salvos em 'imoveis_sc.xlsx'")
