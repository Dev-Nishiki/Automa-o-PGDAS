import os
import time
from datetime import datetime
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

# --- Configurações de Caminhos e Arquivos ---
URL = "https://www.gov.br/receitafederal/pt-br/assuntos/orientacao-tributaria/declaracoes-e-demonstrativos/prestacao-de-informacoes-sobre-recursos-de-exportacao-mantidos-no-exterior-empresas-do-simples-nacional/geraarquivo.html"
ARQUIVO_EXCEL = "Robo PGD Coleta.xlsx"
PASTA_RECIBOS = os.path.abspath("Recibos")

# --- Funções de Auxílio ---

def selecionar_opcao(page, xpath, valor):
    """Seleciona uma opção no menu suspenso com espera de segurança."""
    if valor is None: return
    selector = page.locator(xpath)
    try:
        selector.wait_for(state="visible", timeout=5000)
        # Tenta selecionar pelo texto visível ou pelo valor técnico
        try:
            selector.select_option(label=str(valor).strip())
        except:
            selector.select_option(value=str(valor).strip())
        page.wait_for_timeout(300) # Pausa para o site registrar a mudança
    except Exception as e:
        print(f"Erro ao selecionar opção {valor}: {e}")

def preencher_campo_seguro(page, xpath, valor):
    """Preenche o campo simulando digitação humana para evitar campos vazios."""
    if valor is None: return
    selector = page.locator(xpath)
    try:
        selector.wait_for(state="visible", timeout=5000)
        selector.click()
        selector.fill("")
        # Digita com delay de 40ms entre as teclas para estabilidade
        selector.type(str(valor), delay=40)
    except Exception as e:
        print(f"Erro ao preencher campo {xpath}: {e}")

def preencher_mes(page, numero_mes, valor_1, valor_2):
    """Expande a seção do mês e preenche os respectivos valores."""
    base = "xpath=/html/body/div[1]/div[1]/div/div[2]/div"
    try:
        page.click(f"{base}/h3[{numero_mes}]")
        page.wait_for_timeout(250) # Espera a gaveta do mês abrir
        page.click(f"{base}/div[{numero_mes}]/label[1]/a")
        
        preencher_campo_seguro(page, f"{base}/div[{numero_mes}]/input[5]", valor_1)
        preencher_campo_seguro(page, f"{base}/div[{numero_mes}]/input[14]", valor_2)
    except Exception as e:
        print(f"Erro ao processar o mês {numero_mes}: {e}")

# --- Execução do Fluxo ---

# Cria a pasta de recibos se não existir
os.makedirs(PASTA_RECIBOS, exist_ok=True)

try:
    planilha = load_workbook(ARQUIVO_EXCEL)
    aba = planilha.active
except Exception as e:
    print(f"Erro crítico: Não foi possível abrir o arquivo {ARQUIVO_EXCEL}. {e}")
    exit()

with sync_playwright() as p:
    # Inicia o Chrome instalado no Windows
    browser = p.chromium.launch(channel="chrome", headless=False)
    # Configura o contexto para aceitar downloads automaticamente
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    print("Iniciando processamento da planilha...")

    # Loop pelas linhas da planilha (começando na 2)
    for linha in range(2, aba.max_row + 1):
        # Mapeamento dinâmico das colunas
        v = {col: aba[f"{col}{linha}"].value for col in [
            "A","B","C","D","E","F","G","H","I","J","K","L","O","P","S","T",
            "W","X","AA","AB","AE","AF","AI","AJ","AM","AN","AQ","AR","AU","AV",
            "AY","AZ","BC","BD"
        ]}
        
        # CONDIÇÃO DE PARADA: Se o CNPJ (Coluna A) estiver vazio, finaliza o script
        if v["A"] is None:
            print(f"Linha {linha} está vazia. Finalizando o fluxo agora.")
            break 

        cnpj_limpo = str(v["A"]).strip().replace(".", "").replace("/", "").replace("-", "")
        print(f"--- Processando Empresa: {cnpj_limpo} (Linha {linha}) ---")

        try:
            # Acessa o site e espera carregar
            page.goto(URL, wait_until="load")

            # 1. Dados Iniciais
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/input[1]", v["B"])
            selecionar_opcao(page, "xpath=/html/body/div[1]/div[1]/div/select[1]", v["C"])
            selecionar_opcao(page, "xpath=/html/body/div[1]/div[1]/div/select[2]", v["D"])
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/input[2]", v["E"])

            # 2. Dados do Responsável
            page.click("xpath=/html/body/div[1]/div[1]/div/div[1]/h3")
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[1]/div/div[1]/div/input[1]", v["F"])
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[1]/div/div[1]/div/input[2]", v["G"])
            selecionar_opcao(page, "xpath=/html/body/div[1]/div[1]/div/div[1]/div/div[1]/div/select", v["H"])
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[1]/div/div[1]/div/input[3]", v["I"])

            # 3. Movimentação (Janeiro)
            page.click("xpath=/html/body/div[1]/div[1]/div/div[2]/h3")
            page.click("xpath=/html/body/div[1]/div[1]/div/div[2]/div/h3[1]")
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[2]/div/div[1]/input[1]", v["J"])
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[2]/div/div[1]/input[5]", v["K"])
            preencher_campo_seguro(page, "xpath=/html/body/div[1]/div[1]/div/div[2]/div/div[1]/input[14]", v["L"])

            # 4. Outros Meses (Fevereiro a Dezembro)
            meses_config = [
                (2,"O","P"),(3,"S","T"),(4,"W","X"),(5,"AA","AB"),(6,"AE","AF"),
                (7,"AI","AJ"),(8,"AM","AN"),(9,"AQ","AR"),(10,"AU","AV"),(11,"AY","AZ"),(12,"BC","BD")
            ]
            for m_num, col1, col2 in meses_config:
                preencher_mes(page, m_num, v[col1], v[col2])

            # 5. Interceptação e Salvamento do Download
            with page.expect_download() as download_info:
                page.click("xpath=/html/body/div[1]/input[2]") # Botão Salvar Arquivo
            
            download = download_info.value
            caminho_arquivo = os.path.join(PASTA_RECIBOS, f"{cnpj_limpo}.txt")
            download.save_as(caminho_arquivo)

            # 6. Atualização da Planilha de Controle
            aba[f"BF{linha}"] = "Transmitido"
            aba[f"BG{linha}"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            planilha.save(ARQUIVO_EXCEL)
            
            print(f"Sucesso: Arquivo salvo em {caminho_arquivo}")

        except Exception as e:
            print(f"Falha ao processar linha {linha}: {e}")
            continue # Tenta a próxima empresa se esta falhar

    # --- Fim do Loop ---
    print("\n" + "="*50)
    print("PROCESSO FINALIZADO: Todas as empresas foram tratadas.")
    print("="*50)
    
    browser.close() # Encerra o navegador e o script termina