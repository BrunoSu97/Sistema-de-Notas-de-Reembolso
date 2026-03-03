# Sistema de Notas de Reembolso - Automacao de Copias e Impressoes

Sistema web completo para automacao do processo de extracao de dados de impressao, geracao de notas de reembolso em PDF e upload automatico para Google Drive.

## Visao Geral

Este projeto automatiza o fluxo de trabalho de uma empresa de administracao de condominios, substituindo um processo manual que envolvia:

1. **Extracao manual** de relatorios de impressao do servidor PaperCut
2. **Calculo manual** de custos por condominio
3. **Criacao manual** de notas de reembolso em PDF
4. **Upload manual** para Google Drive

Agora, todo o processo e feito com poucos cliques atraves de uma interface web moderna.

## Funcionalidades

### Extracao Automatizada (Selenium)
- Login automatico no servidor PaperCut
- Download e processamento de relatorios CSV
- Conversao automatica de CSV para JSON estruturado
- Suporte a periodo customizado (mes/ano/dia final)

### Geracao de PDFs
- Template profissional de nota de reembolso
- Sistema de fallback triplo para geracao de PDF:
  - **WeasyPrint** (prioridade - melhor qualidade)
  - **PDFKit/wkhtmltopdf** (fallback)
  - **ReportLab** (ultimo recurso)
- Geracao individual, por intervalo ou em lote
- Processamento em background com Server-Sent Events (SSE) para progresso em tempo real

### Google Drive
- Upload automatico de PDFs e planilhas Excel
- Estrutura de pastas organizada por ano/mes
- Suporte a OAuth 2.0 e Service Account
- Compartilhamento automatico de arquivos

### Interface Web
- Dashboard com cards interativos (DaisyUI + TailwindCSS)
- CRUD completo de documentos processados
- Importacao de dados via Excel
- Modal de progresso em tempo real com SSE
- Formularios com validacao (Flask-WTF + CSRF)

### API REST
- Endpoint unico para execucao completa do fluxo
- Autenticacao JWT
- Health check para monitoramento
- Suporte a integracao com orquestrador externo

### Geracao de Excel
- Planilha formatada para importacao no sistema financeiro
- Cabecalhos estilizados com openpyxl
- Formatacao automatica de codigos e valores

## Arquitetura

```
projeto/
├── server.py                 # Aplicacao Flask principal (~2700 linhas)
│                              # - Rotas web e API REST
│                              # - Geracao de PDFs (3 engines)
│                              # - Geracao de Excel formatado
│                              # - SSE para progresso em tempo real
│                              # - Processamento em threads
├── automation.py             # Automacao Selenium
│                              # - Extracao PaperCut (CSV)
│                              # - Processamento de dados
├── drive_upload.py           # Gerenciador Google Drive API
│                              # - Auth OAuth 2.0 / Service Account
│                              # - Upload com estrutura de pastas
│                              # - Compartilhamento automatico
├── base_automacao.py         # Classe base Selenium
├── formulario_web.py         # Formularios Flask-WTF
├── templates/
│   ├── base.html             # Layout base (navbar + footer)
│   ├── index.html            # Dashboard principal
│   ├── lista_documentos.html # Listagem com resumo e acoes
│   ├── nota_reembolso.html   # Template PDF da nota
│   ├── gerar_notas.html      # Interface de geracao
│   ├── loading.html          # Tela de progresso SSE
│   ├── editar_documento.html # Edicao de registros
│   ├── adicionar_documento.html
│   └── importar_documentos.html
├── static/
│   ├── src/input.css         # TailwindCSS source
│   └── dist/output.css       # CSS compilado
├── config/                   # Credenciais (gitignored)
├── files/                    # Dados processados e PDFs
├── requirements.txt          # Dependencias Python
├── package.json              # Dependencias Node (TailwindCSS)
└── tailwind.config.js        # Configuracao TailwindCSS + DaisyUI
```

## Stack Tecnologico

### Backend
| Tecnologia | Uso |
|---|---|
| **Python 3.x** | Linguagem principal |
| **Flask 2.0+** | Framework web |
| **Selenium 4.0+** | Automacao de browser |
| **Google Drive API v3** | Upload e gestao de arquivos |
| **PyJWT** | Autenticacao de API |

### Geracao de Documentos
| Tecnologia | Uso |
|---|---|
| **WeasyPrint** | Geracao de PDF (HTML -> PDF) |
| **PDFKit** | Fallback PDF via wkhtmltopdf |
| **ReportLab** | Fallback PDF programatico |
| **Pandas + openpyxl** | Processamento e geracao Excel |

### Frontend
| Tecnologia | Uso |
|---|---|
| **TailwindCSS 3.4** | Framework CSS utilitario |
| **DaisyUI 4.7** | Componentes UI |
| **Font Awesome 6.4** | Icones |
| **Jinja2** | Template engine |
| **Server-Sent Events** | Progresso em tempo real |

## Destaques Tecnicos

- **Fallback triplo de PDF**: Sistema robusto que tenta 3 engines diferentes, garantindo que o PDF sempre sera gerado
- **SSE (Server-Sent Events)**: Progresso em tempo real sem polling, com interface responsiva
- **Thread-safe**: Processamento em background com locks para acesso seguro a dados compartilhados
- **Google Drive dual-auth**: Suporte tanto a OAuth 2.0 (conta pessoal) quanto Service Account (drives compartilhados)
- **Importacao flexivel**: Mapeamento inteligente de colunas Excel com fallback para nomes alternativos
- **API REST**: Endpoint completo para integracao com sistemas externos e orquestradores

## Como Executar

### Pre-requisitos
- Python 3.8+
- Node.js (para compilar TailwindCSS)
- Google Chrome + ChromeDriver
- wkhtmltopdf (opcional, para PDFKit)
- GTK Runtime (opcional, para WeasyPrint no Windows)

### Instalacao

```bash
# Instalar dependencias Python
pip install -r requirements.txt

# Instalar dependencias Node
npm install

# Compilar CSS
npm run build-css

# Configurar variaveis de ambiente
cp .env.example .env
# Editar .env com suas credenciais

# Iniciar servidor
python server.py
```

O servidor estara disponivel em `http://localhost:3510`

## Variaveis de Ambiente

Consulte o arquivo `.env.example` para todas as variaveis necessarias. As credenciais **nunca** devem ser commitadas no repositorio.

## Screenshots

> Interface web com dashboard, listagem de documentos e modal de progresso em tempo real.

## Autor

Desenvolvido como solucao de automacao interna, demonstrando habilidades em:
- Desenvolvimento web full-stack (Python/Flask + TailwindCSS)
- Automacao com Selenium
- Integracao com APIs (Google Drive, PaperCut)
- Geracao de documentos (PDF e Excel)
- Design de API REST com JWT
- Processamento assincrono e comunicacao em tempo real (SSE)
