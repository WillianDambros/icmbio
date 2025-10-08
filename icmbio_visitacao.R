############################################## icmbio Visitacao ################

reticulate::use_python(system("where python", intern = TRUE))

reticulate::py_run_string("
import time
import pandas as pd
from seleniumwire import webdriver
from selenium.webdriver.common.by import By
import os
from pathlib import Path
import glob

# Caminho de download
download_dir = Path(os.getcwd())

options = webdriver.ChromeOptions()
prefs = {
    'download.default_directory': str(download_dir),
    'download.prompt_for_download': False,
    'directory_upgrade': True,
    'safebrowsing.enabled': True
}
options.add_experimental_option('prefs', prefs)

driver = webdriver.Chrome(options=options)

url = 'https://dados.gov.br/dados/conjuntos-dados/visitacao-em-unidades-de-conservacao-federais'
driver.get(url)
time.sleep(5)

# Recursos
botao_recursos = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/header/button')
botao_recursos.click()
time.sleep(5)

# Acessar recurso (faz download)
botao_csv = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/div/div/div[2]/div[2]/div/button[1]')
botao_csv.click()
time.sleep(10)  # aguarda o download terminar

driver.quit()

# 🔹 Renomear automaticamente o arquivo mais recente baixado

arquivos = list(download_dir.glob('*.xlsx'))
if arquivos:
    arquivo_mais_recente = max(arquivos, key=os.path.getctime)
    novo_nome = download_dir / 'icmbio_visitacao.xlsx'
    os.replace(arquivo_mais_recente, novo_nome)
    print(f'Arquivo renomeado para: {novo_nome}')
    
")

icmbio_visitacao <- readxl::read_excel(paste0(getwd(), "/icmbio_visitacao.xlsx"),
                                       skip = 1)

icmbio_visitacao |> dplyr::glimpse()

icmbio_visitacao <-  icmbio_visitacao |> tidyr::pivot_longer(
  cols = matches("^\\d{4}$"),
  names_to = "ano",
  values_to = "visitantes"
)

icmbio_visitacao <- icmbio_visitacao |>
  dplyr::mutate(
    ano = as.integer(ano),                # garante que ano seja numérico
    data = lubridate::ymd(paste0(ano, "-01-01"))     # cria coluna data no 1º de janeiro
  )

#################################################### icmbio UCs ################

# Baixando os dados

reticulate::use_python(system("where python", intern = TRUE))

reticulate::py_run_string("
import time
import pandas as pd
from seleniumwire import webdriver
from selenium.webdriver.common.by import By
import os
from pathlib import Path
import glob

# Caminho de download
download_dir = Path(os.getcwd())

options = webdriver.ChromeOptions()
prefs = {
    'download.default_directory': str(download_dir),
    'download.prompt_for_download': False,
    'directory_upgrade': True,
    'safebrowsing.enabled': True
}
options.add_experimental_option('prefs', prefs)

driver = webdriver.Chrome(options=options)

url = 'https://dados.gov.br/dados/conjuntos-dados/atributos-das-unidades-de-conservacao-federais'
driver.get(url)
time.sleep(5)

# Recursos
botao_recursos = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/header/button')
botao_recursos.click()
time.sleep(5)

# Acessar recurso (faz download)
botao_csv = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/div/div/div[2]/div[2]/div/button[1]')
botao_csv.click()
time.sleep(10)  # aguarda o download terminar

driver.quit()

# 🔹 Renomear automaticamente o arquivo mais recente baixado
arquivos = list(download_dir.glob('*.xlsx'))
if arquivos:
    arquivo_mais_recente = max(arquivos, key=os.path.getctime)
    novo_nome = download_dir / 'icmbio_ucs.xlsx'
    os.replace(arquivo_mais_recente, novo_nome)
    print(f'Arquivo renomeado para: {novo_nome}')

")

#####  Lendo as informações

icmbio_atributos <- 
  readxl::read_excel(paste0(getwd(), "/icmbio_ucs.xlsx"),
                                       skip = 2)
icmbio_atributos |> dplyr::glimpse()

colunas_remover <- c(
  "...1",
  "Nome da Unidade de Conservação",
  "Gerência Regional",
  "Atos legais (Criação ou redefinição)",
  "Bioma para fins de Compensação de Reserva Legal"
)

icmbio_atributos <- icmbio_atributos |>
  dplyr::select(-dplyr::any_of(colunas_remover)) |>
  dplyr::rename(
    `bioma 50 ou mais` = `Bioma* (IBGE 1:250mil). Para as UCs que ocorrem em mais de um bioma, é considerado apenas o bioma que abrange 50% ou mais de seu território`
  )

icmbio_atributos |> dplyr::glimpse()


icmbio_visitacao <- icmbio_visitacao |>
  dplyr::left_join(icmbio_atributos, by = c("CNUC" = "Código CNUC (MMA)"))


icmbio_visitacao |> dplyr::glimpse()

################################################## ICMBIO_SANGE_RESULTADOS #####

reticulate::use_python(system("where python", intern = TRUE))

reticulate::py_run_string("
import time
import pandas as pd
from seleniumwire import webdriver
from selenium.webdriver.common.by import By
import os
from pathlib import Path
import glob

# Caminho de download
download_dir = Path(os.getcwd())

options = webdriver.ChromeOptions()
prefs = {
    'download.default_directory': str(download_dir),
    'download.prompt_for_download': False,
    'directory_upgrade': True,
    'safebrowsing.enabled': True
}
options.add_experimental_option('prefs', prefs)

driver = webdriver.Chrome(options=options)

url = 'https://dados.gov.br/dados/conjuntos-dados/sistema-de-analise-e-monitoramento-da-efetividade-de-gestao-samge'
driver.get(url)
time.sleep(5)

# Recursos
botao_recursos = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/header/button')
botao_recursos.click()
time.sleep(5)

# Acessar recurso (faz download)
botao_csv = driver.find_element(By.XPATH, '/html/body/div/section/div/div[3]/div[2]/div[3]/div[2]/div/div[1]/div[2]/div[2]/div/button[1]')
botao_csv.click()
time.sleep(10)  # aguarda o download terminar

driver.quit()

# 🔹 Renomear automaticamente o arquivo mais recente baixado

arquivos = list(download_dir.glob('*.csv'))
if arquivos:
    arquivo_mais_recente = max(arquivos, key=os.path.getctime)
    novo_nome = download_dir / 'icmbio_sange_resultados.csv'  # nome do arquivo
    os.replace(arquivo_mais_recente, novo_nome)
    print(f'Arquivo renomeado para: {novo_nome}')
    
")

icmbio_sange_resultados <- 
  readr::read_csv2(paste0(getwd(), "/icmbio_sange_resultados.csv"),
                   col_select = c("CNUC", 
                                  "Nome da UC",
                                  "Municípios Abrangidos",
                                  "Latitude",
                                  "Longitude"))


icmbio_sange_resultados |> dplyr::glimpse()

icmbio_visitacao <- icmbio_visitacao |>
  dplyr::left_join(icmbio_sange_resultados, by = c("CNUC" = "CNUC"), multiple = "any")

# writing PostgreSQL

source("X:/POWER BI/NOVOCAGED/conexao.R")

RPostgres::dbListTables(conexao)

schema_name <- "icmbio"

table_name <- "icmbio_visitacao"

DBI::dbSendQuery(conexao, paste0("CREATE SCHEMA IF NOT EXISTS ", schema_name))

RPostgres::dbWriteTable(conexao,
                        name = DBI::Id(schema = schema_name,table = table_name),
                        value = icmbio_visitacao,
                        row.names = FALSE, overwrite = TRUE)

RPostgres::dbDisconnect(conexao)
