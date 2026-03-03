from selenium import webdriver
from selenium.webdriver.chrome.options import Options
import os

class SeleniumBase:
    def __init__(self):
        self.driver = None
        self.inicializar_driver()

    def inicializar_driver(self):
        """Inicializa o driver do Chrome com as configuracoes adequadas"""
        try:
            chrome_options = Options()
            chrome_options.add_argument("--start-maximized")
            # chrome_options.add_argument("--headless")
            # Configura diretorio de download para a pasta 'files'
            prefs = {
                "download.default_directory": os.path.join(os.getcwd(), "files"),
                "download.prompt_for_download": False,
                "download.directory_upgrade": True
            }
            chrome_options.add_experimental_option("prefs", prefs)

            self.driver = webdriver.Chrome(options=chrome_options)
            return True
        except Exception as e:
            print(f"Erro ao inicializar driver: {e}")
            return False

    def fechar(self):
        """Fecha o driver do Chrome"""
        if self.driver:
            self.driver.quit()
