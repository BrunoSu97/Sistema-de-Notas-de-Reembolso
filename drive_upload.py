import os
import json
import pickle
from datetime import datetime
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from dotenv import load_dotenv

load_dotenv()

class GoogleDriveManager:
    def __init__(self):
        # Escopos necessarios para o Google Drive
        self.SCOPES = ['https://www.googleapis.com/auth/drive']

        # Caminhos dos arquivos de credenciais
        self.OAUTH_CLIENT_FILE = 'config/credentials.json'
        self.SERVICE_ACCOUNT_FILE = 'config/credentials_service_account.json'
        self.TOKEN_FILE = 'token.pickle'

        # IDs das pastas no Google Drive (via variaveis de ambiente)
        self.SHARED_DRIVE_FOLDER_ID = os.environ.get('GOOGLE_DRIVE_FOLDER_ID', '')
        self.AUTOMACOES_FOLDER_ID = os.environ.get('GOOGLE_DRIVE_SHARED_DRIVE_ID', '')
        self.YEAR_FOLDER_ID = None
        self.MONTHLY_FOLDER_ID = None

        # Email para compartilhamento automatico (apenas Service Account)
        self.PERSONAL_EMAIL = os.environ.get('GOOGLE_PERSONAL_EMAIL', None)

        # Tipo de autenticacao preferida
        self.AUTH_TYPE = self.detect_auth_type()

        self.service = None

    def detect_auth_type(self):
        """Detecta qual tipo de autenticacao usar baseado nos arquivos disponiveis"""
        if os.path.exists(self.SERVICE_ACCOUNT_FILE):
            print("AUTH: Service Account detectado")
            return 'service_account'
        elif os.path.exists(self.OAUTH_CLIENT_FILE):
            print("AUTH: OAuth 2.0 detectado")
            return 'oauth'
        else:
            print("ERROR: Nenhuma credencial encontrada")
            return None

    def switch_to_service_account(self):
        """Forca o uso do Service Account"""
        if os.path.exists(self.SERVICE_ACCOUNT_FILE):
            self.AUTH_TYPE = 'service_account'
            return True
        return False

    def switch_to_oauth(self):
        """Volta para OAuth 2.0"""
        if os.path.exists(self.OAUTH_CLIENT_FILE):
            self.AUTH_TYPE = 'oauth'
            return True
        return False

    def set_personal_email(self, email):
        """Define o email pessoal para compartilhamento automatico"""
        if self.AUTH_TYPE == 'service_account':
            self.PERSONAL_EMAIL = email
            print(f"OK: Email pessoal configurado: {email}")

    def authenticate_oauth(self):
        """Autentica usando OAuth 2.0 (conta pessoal)"""
        try:
            creds = None

            if os.path.exists(self.TOKEN_FILE):
                with open(self.TOKEN_FILE, 'rb') as token:
                    creds = pickle.load(token)

            if not creds or not creds.valid:
                if creds and creds.expired and creds.refresh_token:
                    creds.refresh(Request())
                else:
                    if not os.path.exists(self.OAUTH_CLIENT_FILE):
                        raise FileNotFoundError(f"Arquivo {self.OAUTH_CLIENT_FILE} nao encontrado.")

                    flow = InstalledAppFlow.from_client_secrets_file(
                        self.OAUTH_CLIENT_FILE, self.SCOPES)
                    creds = flow.run_local_server(port=8080)

                with open(self.TOKEN_FILE, 'wb') as token:
                    pickle.dump(creds, token)

            self.service = build('drive', 'v3', credentials=creds)
            print("OK: Autenticacao OAuth 2.0 realizada")
            return True

        except Exception as e:
            print(f"ERROR: Erro na autenticacao OAuth: {e}")
            return False

    def authenticate_service_account(self):
        """Autentica usando Service Account"""
        try:
            if not os.path.exists(self.SERVICE_ACCOUNT_FILE):
                raise FileNotFoundError(f"Arquivo {self.SERVICE_ACCOUNT_FILE} nao encontrado.")

            credentials = service_account.Credentials.from_service_account_file(
                self.SERVICE_ACCOUNT_FILE, scopes=self.SCOPES)

            self.service = build('drive', 'v3', credentials=credentials)
            print("OK: Autenticacao Service Account realizada")
            return True

        except Exception as e:
            print(f"ERROR: Erro na autenticacao Service Account: {e}")
            return False

    def authenticate(self):
        """Autentica com o Google Drive API usando o metodo disponivel"""
        if self.AUTH_TYPE == 'oauth':
            return self.authenticate_oauth()
        elif self.AUTH_TYPE == 'service_account':
            return self.authenticate_service_account()
        else:
            print("ERROR: Nenhum metodo de autenticacao disponivel")
            return False

    def get_year_folder_name(self, custom_date=None):
        if custom_date:
            return custom_date.strftime("%Y")
        return datetime.now().strftime("%Y")

    def get_month_folder_name(self, custom_date=None):
        if custom_date:
            return custom_date.strftime("%m")
        return datetime.now().strftime("%m")

    def create_main_folder_if_not_exists(self, folder_name="PDFs Notas Reembolso"):
        """Cria/usa pasta principal"""
        try:
            if self.AUTH_TYPE == 'service_account':
                if not self.service:
                    if not self.authenticate_service_account():
                        return None

                try:
                    folder_info = self.service.files().get(
                        fileId=self.SHARED_DRIVE_FOLDER_ID,
                        supportsAllDrives=True,
                        fields="id, name, parents"
                    ).execute()

                    self.MAIN_FOLDER_ID = self.SHARED_DRIVE_FOLDER_ID
                    return self.SHARED_DRIVE_FOLDER_ID

                except Exception as e:
                    print(f"ERROR: Erro no acesso direto: {e}")
                    return None
            else:
                # OAuth: cria pasta na conta pessoal
                results = self.service.files().list(
                    q=f"name='{folder_name}' and mimeType='application/vnd.google-apps.folder' and trashed=false",
                    fields="files(id, name)"
                ).execute()

                folders = results.get('files', [])

                if folders:
                    self.MAIN_FOLDER_ID = folders[0]['id']
                else:
                    folder_metadata = {
                        'name': folder_name,
                        'mimeType': 'application/vnd.google-apps.folder'
                    }

                    folder = self.service.files().create(
                        body=folder_metadata, fields='id'
                    ).execute()

                    self.MAIN_FOLDER_ID = folder.get('id')

                return self.MAIN_FOLDER_ID

        except Exception as e:
            print(f"ERROR: Erro ao configurar pasta principal: {e}")
            return None

    def create_year_folder_if_not_exists(self, custom_date=None):
        """Cria a pasta do ano dentro da pasta principal"""
        try:
            if not self.MAIN_FOLDER_ID:
                if not self.create_main_folder_if_not_exists():
                    return None

            year_name = self.get_year_folder_name(custom_date)

            if self.AUTH_TYPE == 'service_account':
                results = self.service.files().list(
                    q=f"name='{year_name}' and mimeType='application/vnd.google-apps.folder' and '{self.MAIN_FOLDER_ID}' in parents and trashed=false",
                    fields="files(id, name)",
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True
                ).execute()
            else:
                results = self.service.files().list(
                    q=f"name='{year_name}' and mimeType='application/vnd.google-apps.folder' and '{self.MAIN_FOLDER_ID}' in parents and trashed=false",
                    fields="files(id, name)"
                ).execute()

            folders = results.get('files', [])

            if folders:
                self.YEAR_FOLDER_ID = folders[0]['id']
            else:
                folder_metadata = {
                    'name': year_name,
                    'mimeType': 'application/vnd.google-apps.folder',
                    'parents': [self.MAIN_FOLDER_ID]
                }

                if self.AUTH_TYPE == 'service_account':
                    folder = self.service.files().create(
                        body=folder_metadata, fields='id', supportsAllDrives=True
                    ).execute()
                else:
                    folder = self.service.files().create(
                        body=folder_metadata, fields='id'
                    ).execute()

                self.YEAR_FOLDER_ID = folder.get('id')

            if self.AUTH_TYPE == 'service_account' and self.PERSONAL_EMAIL:
                self.share_folder_with_user(self.PERSONAL_EMAIL, self.YEAR_FOLDER_ID)

            return self.YEAR_FOLDER_ID

        except Exception as e:
            print(f"ERROR: Erro ao criar pasta do ano: {e}")
            return None

    def create_monthly_folder_if_not_exists(self, custom_date=None):
        """Cria a pasta do mes dentro da pasta do ano"""
        try:
            if not self.YEAR_FOLDER_ID:
                if not self.create_year_folder_if_not_exists(custom_date):
                    return None

            month_name = self.get_month_folder_name(custom_date)

            if self.AUTH_TYPE == 'service_account':
                results = self.service.files().list(
                    q=f"name='{month_name}' and mimeType='application/vnd.google-apps.folder' and trashed=false and '{self.YEAR_FOLDER_ID}' in parents",
                    fields="files(id, name)",
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True
                ).execute()
            else:
                results = self.service.files().list(
                    q=f"name='{month_name}' and mimeType='application/vnd.google-apps.folder' and trashed=false and '{self.YEAR_FOLDER_ID}' in parents",
                    fields="files(id, name)"
                ).execute()

            folders = results.get('files', [])

            if folders:
                self.MONTHLY_FOLDER_ID = folders[0]['id']
            else:
                folder_metadata = {
                    'name': month_name,
                    'mimeType': 'application/vnd.google-apps.folder',
                    'parents': [self.YEAR_FOLDER_ID]
                }

                if self.AUTH_TYPE == 'service_account':
                    folder = self.service.files().create(
                        body=folder_metadata, fields='id', supportsAllDrives=True
                    ).execute()
                else:
                    folder = self.service.files().create(
                        body=folder_metadata, fields='id'
                    ).execute()

                self.MONTHLY_FOLDER_ID = folder.get('id')

            if self.AUTH_TYPE == 'service_account' and self.PERSONAL_EMAIL:
                self.share_folder_with_user(self.PERSONAL_EMAIL, self.MONTHLY_FOLDER_ID)

            return self.MONTHLY_FOLDER_ID

        except Exception as e:
            print(f"ERROR: Erro ao criar pasta do mes: {e}")
            return None

    def create_folder_if_not_exists(self, folder_name="PDFs Notas Reembolso", custom_date=None):
        """Cria estrutura completa de pastas (principal + ano + mes)"""
        try:
            if not self.create_main_folder_if_not_exists(folder_name):
                return None
            if not self.create_year_folder_if_not_exists(custom_date):
                return None
            if not self.create_monthly_folder_if_not_exists(custom_date):
                return None

            print(f"Estrutura de pastas configurada:")
            print(f"  Ano: {self.get_year_folder_name(custom_date)}")
            print(f"  Mes: {self.get_month_folder_name(custom_date)}")

            return self.MONTHLY_FOLDER_ID

        except Exception as e:
            print(f"ERROR: Erro ao configurar pastas: {e}")
            return None

    def upload_file(self, file_path, file_name=None, custom_date=None):
        """Faz upload de um arquivo para o Google Drive na pasta do mes"""
        try:
            if not self.service:
                if not self.authenticate():
                    return None

            if not self.create_folder_if_not_exists(custom_date=custom_date):
                return None

            if not file_name:
                file_name = os.path.basename(file_path)

            file_metadata = {
                'name': file_name,
                'parents': [self.MONTHLY_FOLDER_ID]
            }

            media = MediaFileUpload(file_path, resumable=True)

            if self.AUTH_TYPE == 'service_account':
                file = self.service.files().create(
                    body=file_metadata, media_body=media,
                    fields='id, name, webViewLink', supportsAllDrives=True
                ).execute()
            else:
                file = self.service.files().create(
                    body=file_metadata, media_body=media,
                    fields='id, name, webViewLink'
                ).execute()

            file_id = file.get('id')
            file_link = file.get('webViewLink')

            print(f"OK: Arquivo '{file_name}' enviado para Google Drive!")
            print(f"Link: {file_link}")

            if self.AUTH_TYPE == 'service_account' and self.PERSONAL_EMAIL:
                self.share_file_with_user(self.PERSONAL_EMAIL, file_id)

            return {
                'id': file_id,
                'name': file_name,
                'link': file_link,
                'month': self.get_month_folder_name(custom_date),
                'success': True
            }

        except Exception as e:
            print(f"ERROR: Erro ao enviar arquivo: {e}")
            return {'success': False, 'error': str(e)}

    def upload_multiple_files(self, file_paths, custom_date=None):
        """Faz upload de multiplos arquivos"""
        results = []
        for file_path in file_paths:
            if os.path.exists(file_path):
                result = self.upload_file(file_path, custom_date=custom_date)
                results.append(result)
            else:
                results.append({'success': False, 'error': f'Arquivo nao encontrado: {file_path}'})
        return results

    def list_files_in_folder(self, folder_id=None, month_only=True):
        """Lista arquivos na pasta"""
        try:
            if month_only:
                if not self.MONTHLY_FOLDER_ID:
                    self.create_folder_if_not_exists()
                folder_id = self.MONTHLY_FOLDER_ID
            else:
                if not folder_id:
                    folder_id = self.MAIN_FOLDER_ID

            if not folder_id:
                return []

            results = self.service.files().list(
                q=f"'{folder_id}' in parents and trashed=false",
                fields="files(id, name, createdTime, size, webViewLink)"
            ).execute()

            return results.get('files', [])

        except Exception as e:
            print(f"ERROR: Erro ao listar arquivos: {e}")
            return []

    def share_folder_with_user(self, user_email, folder_id=None):
        """Compartilha a pasta com um usuario especifico"""
        try:
            if not folder_id:
                folder_id = self.MONTHLY_FOLDER_ID

            if not folder_id:
                return False

            try:
                permissions = self.service.permissions().list(fileId=folder_id).execute()
                for perm in permissions.get('permissions', []):
                    if perm.get('emailAddress') == user_email:
                        return True
            except:
                pass

            permission = {
                'type': 'user',
                'role': 'writer',
                'emailAddress': user_email
            }

            self.service.permissions().create(
                fileId=folder_id, body=permission, sendNotificationEmail=False
            ).execute()

            return True

        except Exception as e:
            print(f"ERROR: Erro ao compartilhar pasta: {e}")
            return False

    def share_file_with_user(self, user_email, file_id):
        """Compartilha um arquivo com um usuario"""
        try:
            permission = {
                'type': 'user',
                'role': 'writer',
                'emailAddress': user_email
            }

            self.service.permissions().create(
                fileId=file_id, body=permission, sendNotificationEmail=False
            ).execute()

            return True
        except Exception as e:
            return False

    def get_folder_link(self, folder_id=None, monthly=True):
        if monthly and self.MONTHLY_FOLDER_ID:
            folder_id = self.MONTHLY_FOLDER_ID
        elif not folder_id and self.MAIN_FOLDER_ID:
            folder_id = self.MAIN_FOLDER_ID

        if folder_id:
            return f"https://drive.google.com/drive/folders/{folder_id}"
        return None

    def get_auth_info(self):
        return {
            'type': self.AUTH_TYPE,
            'description': 'OAuth 2.0 - Conta pessoal' if self.AUTH_TYPE == 'oauth' else 'Service Account - Conta tecnica',
            'direct_access': self.AUTH_TYPE == 'oauth',
            'needs_sharing': self.AUTH_TYPE == 'service_account'
        }

    def get_available_methods(self):
        methods = []
        if os.path.exists(self.OAUTH_CLIENT_FILE):
            methods.append('oauth')
        if os.path.exists(self.SERVICE_ACCOUNT_FILE):
            methods.append('service_account')
        return methods

    def refresh_auth_type(self):
        old_type = self.AUTH_TYPE
        self.AUTH_TYPE = self.detect_auth_type()

        if old_type != self.AUTH_TYPE:
            self.service = None
            self.MAIN_FOLDER_ID = None
            self.YEAR_FOLDER_ID = None
            self.MONTHLY_FOLDER_ID = None
            self.authenticate()
        elif not self.service:
            self.authenticate()

        return self.AUTH_TYPE

# Instancia global do gerenciador
drive_manager = GoogleDriveManager()

def get_fresh_drive_manager():
    """Retorna uma nova instancia do GoogleDriveManager"""
    manager = GoogleDriveManager()

    if manager.AUTH_TYPE == 'service_account':
        manager.authenticate_service_account()

    return manager
