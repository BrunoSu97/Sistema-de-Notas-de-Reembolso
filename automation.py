from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
import time
import os
import glob
import pandas as pd
import json
from base_automacao import SeleniumBase
from dotenv import load_dotenv

load_dotenv()

class PaperCutApp(SeleniumBase):
    def __init__(self):
        super().__init__()
        self.base_url = os.environ.get('PAPERCUT_URL', 'http://localhost:9191/admin')

    def fazer_login(self, usuario=None, senha=None):
        """Realiza o processo de login no servidor PaperCut"""
        try:
            # Credenciais via variaveis de ambiente
            if usuario is None:
                usuario = os.environ.get('PAPERCUT_USER', 'admin')
            if senha is None:
                senha = os.environ.get('PAPERCUT_PASSWORD', '')

            self.driver.get(self.base_url)
            print(f"Acessando: {self.base_url}")

            time.sleep(3)

            # Preencher formulario e fazer login
            print("Preenchendo credenciais...")
            self.driver.find_element("xpath", '//*[@id="inputUsername"]').send_keys(usuario)
            self.driver.find_element("xpath", '//*[@id="inputPassword"]').send_keys(senha)
            self.driver.find_element("xpath", '//*[@id="username-password"]/input').click()

            time.sleep(5)

            # Verificar se login foi bem-sucedido
            url_atual = self.driver.current_url
            titulo_atual = self.driver.title

            print(f"URL apos login: {url_atual}")
            print(f"Titulo apos login: {titulo_atual}")

            if "Dashboard" in url_atual or "Painel" in titulo_atual:
                print("Login realizado com sucesso!")
                return True
            else:
                print("Login pode ter falhado - nao chegou ao Dashboard")
                return False

        except Exception as e:
            print(f"Erro no login: {e}")
            return False

    def download_csv(self, data_inicial, data_final):
        """Realiza o download do arquivo CSV de relatorios"""
        try:
            print("Procurando menu Relatorios...")

            # Encontra o menu "Relatorios" pelo texto
            menus = self.driver.find_elements("css selector", "#mainnav li a")
            menu_relatorios = None

            for menu in menus:
                try:
                    texto = menu.text.strip()
                    if "Relatorios" in texto or "Reports" in texto:
                        menu_relatorios = menu
                        print(f"Encontrou menu: {texto}")
                        break
                except:
                    continue

            if menu_relatorios:
                menu_relatorios.click()
                print("Clicou no menu Relatorios...")
            else:
                # Fallback: clica no 8o item
                print("Usando fallback - clicando no 8o item...")
                self.driver.execute_script("document.querySelector('#mainnav > ul > li:nth-child(8) > div > a').click()")

            time.sleep(5)

            # Selecionar periodo especifico
            select_element = self.driver.find_element(By.CSS_SELECTOR, "form[name='Formd'] select[name='$PropertySelection']")
            select_element.click()
            time.sleep(1)

            select = Select(select_element)
            select.select_by_value("5,ADHOC")
            time.sleep(1)

            # Clicar no botao CSV
            csv_button = self.driver.find_element(By.CSS_SELECTOR, "form[name='Formd'] input[name='$ImageSubmit$1']")
            csv_button.click()
            time.sleep(1)

            # Preencher datas
            data_inicio = self.driver.find_element(By.CSS_SELECTOR, "form[name='Form0'] input[name='$DatePicker$3']")
            data_inicio.clear()
            data_inicio.send_keys(data_inicial)

            data_fim = self.driver.find_element(By.CSS_SELECTOR, "form[name='Form0'] input[name='$DatePicker$4']")
            data_fim.clear()
            data_fim.send_keys(data_final)
            time.sleep(1)

            # Gerar CSV
            self.driver.find_element(By.CSS_SELECTOR, "form[name='Form0'] input[name='runButton']").click()

            # Aguardar arquivo na pasta 'files'
            arquivos_existentes = set(glob.glob("files/*.csv"))

            tempo_inicio = time.time()
            while time.time() - tempo_inicio < 60:
                arquivos_atuais = set(glob.glob("files/*.csv"))
                arquivos_novos = arquivos_atuais - arquivos_existentes

                if arquivos_novos:
                    time.sleep(10)  # Garantir que o arquivo terminou de baixar
                    arquivo_original = list(arquivos_novos)[0]
                    novo_nome = "files/copias.csv"
                    if os.path.exists(novo_nome):
                        os.remove(novo_nome)
                    os.rename(arquivo_original, novo_nome)
                    print(f"Arquivo {arquivo_original} renomeado para {novo_nome}")
                    return True
                time.sleep(0.5)

            print("Timeout: Arquivo nao encontrado apos 60 segundos")
            return False

        except Exception as e:
            print(f"Erro ao fazer download do CSV: {e}")
            return False

    def fechar(self):
        """Fecha o driver do Chrome"""
        if self.driver:
            self.driver.quit()

    def processar_csv_para_json(self):
        """Processa o arquivo CSV e converte para JSON com os campos especificos"""
        try:
            csv_path = 'files/copias.csv'

            # Ler o CSV pulando as duas primeiras linhas (formato PaperCut)
            df = pd.read_csv(
                csv_path,
                skiprows=2,
                encoding='latin1',
                sep=';',
                on_bad_lines='skip',
                engine='python'
            )

            print("Colunas disponiveis no CSV:")
            for col in df.columns:
                print(f"'{col}'")

            print(f"\nTotal de linhas no CSV: {len(df)}")

            if len(df) == 0:
                print("CSV esta vazio - nao ha dados para processar")
                return True

            dados_processados = []

            # Detectar nomes das colunas (com ou sem caracteres especiais)
            col_total_impressas = None
            col_total_coloridas = None
            col_comentario = None

            for col in df.columns:
                if 'Total' in col and 'ginas impressas' in col:
                    col_total_impressas = col
                elif 'Total de' in col and 'ginas coloridas' in col:
                    col_total_coloridas = col
                elif 'Coment' in col:
                    col_comentario = col

            print(f"Colunas detectadas:")
            print(f"  Total impressas: {col_total_impressas}")
            print(f"  Total coloridas: {col_total_coloridas}")
            print(f"  Comentario: {col_comentario}")

            for _, row in df.iterrows():
                if pd.isna(row['Nome da conta compartilhada']) or str(row['Nome da conta compartilhada']).strip() == '':
                    continue

                # Calculos das quantidades
                total_impressas = float(row[col_total_impressas])
                total_coloridas = float(row[col_total_coloridas])
                total_preto_branco = total_impressas - total_coloridas
                # Colorida conta 3x o valor de P&B
                quantidade = total_preto_branco + (3 * total_coloridas)

                # Dividir a conta compartilhada (formato: "CODIGO-NOME")
                conta_completa = str(row['Nome da conta compartilhada'])
                codigo, condominio = conta_completa.split('-', 1) if '-' in conta_completa else ('', conta_completa)

                comentario = ''
                if col_comentario and not pd.isna(row[col_comentario]):
                    comentario = str(row[col_comentario])

                item = {
                    'data': row['Data'],
                    'nome_completo': row['Nome completo'],
                    'codigo': codigo.strip(),
                    'condominio': condominio.strip(),
                    'paginas_pb': int(total_preto_branco),
                    'paginas_coloridas': int(total_coloridas),
                    'quantidade': int(quantidade),
                    'comentario': comentario
                }
                dados_processados.append(item)

            # Salvar como JSON
            with open('files/dados_processados.json', 'w', encoding='utf-8') as f:
                json.dump(dados_processados, f, ensure_ascii=False, indent=4)

            # Apagar o arquivo CSV original
            if os.path.exists(csv_path):
                os.remove(csv_path)

            return True

        except Exception as e:
            print(f"Erro ao processar CSV para JSON: {e}")
            import traceback
            print(traceback.format_exc())
            return False

    def executar_extracao(self, data_inicial=None, data_final=None):
        """Executa todo o processo de extracao"""
        try:
            # Se data_final nao for fornecida, usar data/hora atual
            if data_final is None:
                from datetime import datetime
                agora = datetime.now()
                meses_abrev = {
                    1: 'jan', 2: 'fev', 3: 'mar', 4: 'abr',
                    5: 'mai', 6: 'jun', 7: 'jul', 8: 'ago',
                    9: 'set', 10: 'out', 11: 'nov', 12: 'dez'
                }
                data_final = f"{agora.day:02d} {meses_abrev[agora.month]} {agora.year} {agora.hour:02d}:{agora.minute:02d}"

            if data_inicial is None:
                from datetime import datetime
                agora = datetime.now()
                meses_abrev = {
                    1: 'jan', 2: 'fev', 3: 'mar', 4: 'abr',
                    5: 'mai', 6: 'jun', 7: 'jul', 8: 'ago',
                    9: 'set', 10: 'out', 11: 'nov', 12: 'dez'
                }
                data_inicial = f"01 {meses_abrev[agora.month]} {agora.year}"

            print(f"Executando extracao de {data_inicial} ate {data_final}")

            if not self.fazer_login():
                return False, "Falha no login"

            if not self.download_csv(data_inicial, data_final):
                return False, "Falha ao baixar CSV"

            if not self.processar_csv_para_json():
                return False, "Falha ao processar CSV para JSON"

            return True, "Extracao e processamento concluidos com sucesso"

        except Exception as e:
            return False, f"Erro inesperado: {str(e)}"

        finally:
            self.fechar()

class CobrancaCopias(SeleniumBase):
    """Classe para automacao do sistema financeiro (importacao de dados)"""
    def __init__(self):
        super().__init__()
        self.base_url = os.environ.get('AHREAS_URL', '')

    def acessar_pagina(self):
        """Acessa a pagina de cobranca de copias"""
        try:
            self.driver.get(self.base_url)
            time.sleep(3)
            return True, "Pagina de cobranca acessada com sucesso"
        except Exception as e:
            return False, f"Erro ao acessar pagina de cobranca: {str(e)}"

    def login_sistema(self, usuario=None, senha=None):
        """Realiza o login no sistema financeiro"""
        try:
            if usuario is None:
                usuario = os.environ.get('AHREAS_USER', '')
            if senha is None:
                senha = os.environ.get('AHREAS_PASSWORD', '')

            campo_usuario = self.driver.find_element(By.ID, "goLogin_idusuario")
            campo_usuario.clear()
            campo_usuario.send_keys(usuario)

            campo_senha = self.driver.find_element(By.ID, "goLogin_idpassword")
            campo_senha.clear()
            campo_senha.send_keys(senha)

            botao_login = self.driver.find_element(By.ID, "goLogin_btnEntrar")
            botao_login.click()

            time.sleep(3)
            return True, "Login realizado com sucesso"
        except Exception as e:
            return False, f"Erro ao fazer login: {str(e)}"

    def importacao_excel_data(self):
        """Importa o arquivo Excel atraves do botao de importacao"""
        try:
            botao_importar = WebDriverWait(self.driver, 10).until(
                EC.element_to_be_clickable((By.ID, "lkImportar"))
            )
            botao_importar.click()

            time.sleep(2)

            # Muda para o iframe de importacao
            iframe = WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "iframe[name='null']"))
            )
            self.driver.switch_to.frame(iframe)

            caminho_excel = os.path.abspath(os.path.join('files', 'importacao.xlsx'))

            input_file = WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((By.XPATH, '//input[@type="file"]'))
            )
            input_file.send_keys(caminho_excel)

            time.sleep(3)

            try:
                processarButton = WebDriverWait(self.driver, 10).until(
                    EC.element_to_be_clickable((By.ID, "btnProcessar"))
                )
                processarButton.click()
                time.sleep(5)
            except Exception as e:
                print(f"Erro ao clicar no botao processar: {e}")
            finally:
                self.driver.switch_to.default_content()

            return True, "Arquivo Excel importado com sucesso"

        except Exception as e:
            try:
                self.driver.switch_to.default_content()
            except:
                pass
            return False, f"Erro ao importar Excel: {str(e)}"

if __name__ == "__main__":
    app = PaperCutApp()
    sucesso, mensagem = app.executar_extracao()
    print(mensagem)
