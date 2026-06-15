
#PARTE 1
import pandas as pd
import time
import sys
import os
from dotenv import load_dotenv
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import TimeoutException, NoAlertPresentException, NoSuchWindowException
import tkinter as tk
from tkinter import filedialog


# --- CONFIGURACOES ---
if getattr(sys, 'frozen', False):
    base_path = sys._MEIPASS
else:
    base_path = os.path.dirname(os.path.abspath(__file__))

env_path = os.path.join(base_path, ".env")
load_dotenv(env_path)

# Carregando as variáveis do arquivo .env
URL = os.getenv("URL_SISTEMA")
USUARIO = os.getenv("USUARIO_SISTEMA")
SENHA = os.getenv("SENHA_SISTEMA")

# Validação simples para garantir que carregou
if not all([URL, USUARIO, SENHA]):
    print("ERRO: Credenciais não encontradas no arquivo .env")
    sys.exit()
# --- SELECIONAR PLANILHA ---
root = tk.Tk()
root.withdraw()  # Não mostrar janela principal

caminho_planilha = filedialog.askopenfilename(
    title="Selecione a planilha de clientes",
    filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
)

if not caminho_planilha:
    raise Exception("Nenhuma planilha selecionada. Processo cancelado.")

df = pd.read_excel(
    caminho_planilha,
    header=1,
    dtype={"ID Federal": str}
)

# Normaliza CPF
df["ID Federal"] = (
    df["ID Federal"]
    .astype(str)
    .str.replace(r"\D", "", regex=True)
    .str.zfill(11)
)

# Cria lista de CPFs
lista_cpfs = df["ID Federal"].tolist()


log_resultados = []

options = Options()
options.add_argument("--start-maximized")
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 15)

def tratar_alerta():
    try:
        WebDriverWait(driver, 2).until(EC.alert_is_present())
        driver.switch_to.alert.accept()
    except:
        pass

try:
    # 1. LOGIN
    driver.get(URL)
    wait.until(EC.presence_of_element_located((By.ID, "Login1_UserName"))).send_keys(USUARIO)
    wait.until(EC.presence_of_element_located((By.ID, "Login1_Password"))).send_keys(SENHA)
    wait.until(EC.element_to_be_clickable((By.ID, "Login1_iLoginButton"))).click()

    # --- TRATAR ALERTA DE ALTERAÇÃO DE SENHA ---
    tratar_alerta()
    time.sleep(1)


    # 2. ACESSAR PDV
    aba_pdv = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@onclick, \"NextTabControl1','3\") and contains(text(), 'PDV')]")))
    aba_pdv.click()
    
    janela_principal = driver.current_window_handle
    url_busca_caderneta = os.getenv("URL_CADERNETA")

    # --- LOOP DOS CPFs ---
    for cpf in lista_cpfs:
        print(f"\n>>> Processando CPF: {cpf}")
        status = {"cpf": cpf, "status": "Erro", "detalhes": ""}
        
        try:
            # --- RESET DE SEGURANÇA ---
            handles = driver.window_handles
            if len(handles) > 1:
                for h in handles:
                    if h != janela_principal:
                        try:
                            driver.switch_to.window(h)
                            driver.close()
                        except: pass
            
            driver.switch_to.window(janela_principal)
            driver.get(url_busca_caderneta)
            driver.switch_to.default_content()

            # 4. BUSCAR CPF
            try:
                campo_busca = wait.until(EC.presence_of_element_located((By.ID, "ctl00_cphFiltros_txtNomeCNPJCPF")))
            except:
                iframes = driver.find_elements(By.TAG_NAME, "iframe")
                for f in iframes:
                    driver.switch_to.frame(f)
                    try:
                        campo_busca = driver.find_element(By.ID, "ctl00_cphFiltros_txtNomeCNPJCPF")
                        break
                    except: driver.switch_to.default_content()

            campo_busca.clear()
            campo_busca.send_keys(cpf)
            campo_busca.send_keys(Keys.ENTER)
            
            # 5. SELECIONAR CLIENTE
            try:
                link = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'ComercialLCaderneta.aspx?id=')]")))
                driver.execute_script("arguments[0].click();", link)
            except:
                status["detalhes"] = "Cliente não encontrado."
                log_resultados.append(status)
                continue

            # 6. NOVO AJUSTE
            btn_ajuste = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cphLeft_ibtnNovoLancamentoDeAjuste")))
            driver.execute_script("arguments[0].click();", btn_ajuste)
            
            wait.until(EC.number_of_windows_to_be(2))
            for h in driver.window_handles:
                if h != janela_principal:
                    driver.switch_to.window(h)
                    break
            
            el_saldo = wait.until(EC.presence_of_element_located((By.ID, "ctl00_cph_conteudo_lblSaldoAtual")))
            wait.until(lambda d: el_saldo.text.strip() != "")
            saldo_texto = el_saldo.text.split(" ")[-1]
            
            if "0,00" in saldo_texto:
                status["status"] = "Sucesso"
                status["detalhes"] = "Saldo já estava zerado."
            else:
                wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cph_conteudo_txtValorLancamento"))).send_keys(saldo_texto)
                dropdown = wait.until(EC.presence_of_element_located((By.ID, "ctl00_cph_conteudo_ddlFormaPagamento")))
                Select(dropdown).select_by_visible_text("Caderneta")
            
                btn1 = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "input[id*='ibtnConfirmarLancamento'], input[id*='ibtnConfirmarLançamento']")))
                driver.execute_script("arguments[0].click();", btn1)
                tratar_alerta()

                btn_final = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cph_conteudo_ibtnConfirmar")))
                driver.execute_script("arguments[0].click();", btn_final)
                tratar_alerta()
                
                status["status"] = "Sucesso"
                status["detalhes"] = f"Zerado: {saldo_texto}"

            print(f"Resultado: {status['detalhes']}")
            log_resultados.append(status)

        except Exception as e_item:
            print(f"Erro no CPF {cpf}: {str(e_item)[:50]}...")
            status["detalhes"] = str(e_item)[:50]
            log_resultados.append(status)
            continue

    # --- FINALIZOU O LOOP: AGUARDAR 1 MINUTO E REBUSCAR O PRIMEIRO ---
    print("\nTodos os CPFs processados. Aguardando 1 minuto na tela de consulta...")
    
    for h in driver.window_handles:
        if h != janela_principal:
            try:
                driver.switch_to.window(h)
                driver.close()
            except: pass
    
    driver.switch_to.window(janela_principal)
    driver.get(url_busca_caderneta)
       
    
    #FIM PARTE 1
    
    
    time.sleep(10) 
    
#PARTE 2
    
    print("\n--- INICIANDO REPROCESSAMENTO DE TODOS OS CPFs ---")
    
    # Loop percorrendo a planilha
    for index, linha in df.iterrows():
        cpf_atual = linha["ID Federal"]
        valor_novo_original = linha["Valor Total"]*100

        
        print(f"\n>>> Processando {index + 1}/{len(df)} | CPF: {cpf_atual}")
        
        # Garante que estamos na janela principal e na tela de busca
        driver.switch_to.window(janela_principal)
        driver.switch_to.default_content()

        # 1. Localizar o campo de busca
        campo_final = None
        try:
            campo_final = wait.until(EC.presence_of_element_located((By.ID, "ctl00_cphFiltros_txtNomeCNPJCPF")))
        except:
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            for f in iframes:
                driver.switch_to.frame(f)
                try:
                    campo_final = driver.find_element(By.ID, "ctl00_cphFiltros_txtNomeCNPJCPF")
                    break
                except:
                    driver.switch_to.default_content()

        if campo_final:
            campo_final.clear()
            campo_final.send_keys(cpf_atual)
            campo_final.send_keys(Keys.ENTER)
            
            # --- CLICAR NO NOME DO CLIENTE ---
            time.sleep(3) 
            link_clicado = False
            try:
                link_final = WebDriverWait(driver, 7).until(EC.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'ComercialLCaderneta.aspx?id=')]")))
                driver.execute_script("arguments[0].click();", link_final)
                link_clicado = True
            except:
                driver.switch_to.default_content()
                iframes = driver.find_elements(By.TAG_NAME, "iframe")
                for f in iframes:
                    driver.switch_to.frame(f)
                    try:
                        link_final = driver.find_element(By.XPATH, "//a[contains(@href, 'ComercialLCaderneta.aspx?id=')]")
                        driver.execute_script("arguments[0].click();", link_final)
                        link_clicado = True
                        break
                    except:
                        driver.switch_to.default_content()

            if link_clicado:
                # --- CLICAR EM "EDITAR CADERNETA" ---
                time.sleep(2)
                botao_editado = False
                try:
                    btn_editar = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "ctl00_cphLeft_ibtnEditarCaderneta")))
                    driver.execute_script("arguments[0].click();", btn_editar)
                    botao_editado = True
                except:
                    # Se falhar, tenta procurar o botão de editar em iframes
                    driver.switch_to.default_content()
                    iframes = driver.find_elements(By.TAG_NAME, "iframe")
                    for f in iframes:
                        driver.switch_to.frame(f)
                        try:
                            btn_editar = driver.find_element(By.ID, "ctl00_cphLeft_ibtnEditarCaderneta")
                            driver.execute_script("arguments[0].click();", btn_editar)
                            botao_editado = True
                            break
                        except:
                            driver.switch_to.default_content()
                
                if botao_editado:
                    # --- MANIPULAR O POP-UP ---
                    try:
                        wait.until(lambda d: len(d.window_handles) > 1)
                        pop_up = driver.window_handles[-1]
                        driver.switch_to.window(pop_up)
                        
                        # Inserir Valor
                        campo_valor = wait.until(EC.presence_of_element_located((By.ID, "ctl00_cph_conteudo_txtValor")))
                        valor_formatado = str(valor_novo_original).replace('.', ',')
                        driver.execute_script("arguments[0].value = '';", campo_valor)
                        time.sleep(1)
                        campo_valor.send_keys(valor_formatado)
                        campo_valor.send_keys(Keys.TAB)

                        # Salvar e Confirmar
                        btn_salvar = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cph_conteudo_ibtnSalvar")))
                        driver.execute_script("arguments[0].click();", btn_salvar)
                        tratar_alerta()

                        time.sleep(2)
                        btn_confirmar = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cph_conteudo_ibtnSalvarEdicao")))
                        driver.execute_script("arguments[0].click();", btn_confirmar)
                        tratar_alerta()
                        
                        # --- CLICAR NO FECHAR DO POP-UP ---
                        print("Clicando em Fechar pop-up...")
                        time.sleep(1)
                        btn_fechar = wait.until(EC.element_to_be_clickable((By.ID, "ctl00_cph_conteudo_ibtnFechar")))
                        driver.execute_script("arguments[0].click();", btn_fechar)
                        
                        # Segurança: se a janela não fechou sozinha, força o fechamento
                        time.sleep(1)
                        if len(driver.window_handles) > 1:
                            driver.close()

                        # VOLTAR PARA JANELA PRINCIPAL
                        driver.switch_to.window(janela_principal)
                        driver.switch_to.default_content()

                        # --- CLICAR NO BOTÃO VOLTAR PARA LISTA (NA TELA PRINCIPAL) ---
                        print("Voltando para a listagem...")
                        try:
                            # Tenta pelo Title que você passou
                            btn_voltar = wait.until(EC.element_to_be_clickable((By.XPATH, "//input[@title='Retornar a listagem de Cadernetas']")))
                            driver.execute_script("arguments[0].click();", btn_voltar)
                        except:
                            # Tenta pelo ID se o Title falhar
                            btn_voltar = driver.find_element(By.ID, "ctl00_cphFiltros_uc_AcoesDetalhe1_ctl00")
                            driver.execute_script("arguments[0].click();", btn_voltar)
                        
                        print(f"Sucesso: CPF {cpf_atual}")

                    except Exception as e_popup:
                        print(f"Erro no pop-up: {e_popup}")
                        if len(driver.window_handles) > 1:
                            driver.close()
                        driver.switch_to.window(janela_principal)
                else:
                    print(f"Não encontrou botão editar para {cpf_atual}")
            else:
                print(f"Cliente {cpf_atual} não encontrado.")
        else:
            print(f"Campo busca não disponível para {cpf_atual}")

    print("\n--- FIM DO PROCESSAMENTO ---")

except Exception as e:
    print(f"ERRO CRÍTICO NA PARTE 2: {e}")

finally:
    if log_resultados:
        pd.DataFrame(log_resultados).to_excel("resultado_processamento.xlsx", index=False)
        print("\nRelatório gerado.")
    driver.quit()
    
    #FIM PARTE 2