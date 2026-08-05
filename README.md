# Controle de CNDs

![Python](https://img.shields.io/badge/Python-3.11+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![PySide6](https://img.shields.io/badge/PySide6-Desktop-41CD52?style=for-the-badge&logo=qt&logoColor=white)
![SQLite](https://img.shields.io/badge/SQLite-Database-003B57?style=for-the-badge&logo=sqlite&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Import%20%26%20Export-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-111827?style=for-the-badge)

Sistema desktop em Python para controle, acompanhamento e gestão de CNDs, desenvolvido para substituir planilhas manuais por uma aplicação local, organizada e instalável.

O projeto combina automação fiscal, interface gráfica, banco SQLite e exportação de relatórios em Excel, com foco em rotinas administrativas, fiscais e contábeis que exigem acompanhamento frequente de certidões.

## Visão Geral

Empresas que acompanham certidões negativas de débitos costumam depender de planilhas, controles manuais e verificações recorrentes. Essa abordagem aumenta o risco de perda de prazo, duplicidade de informações e baixa rastreabilidade.

O Controle de CNDs centraliza os registros em uma aplicação desktop, calcula automaticamente o status de vencimento e prioriza os itens que exigem atenção.

## Funcionalidades

- Cadastro, edição e exclusão de CNDs.
- Busca por CNPJ ou razão social.
- Filtros por responsável e tipo de certidão.
- Cálculo automático de status:
  - `Vencida`
  - `Alerta`
  - `Regular`
- Contagem de dias até o vencimento.
- Ordenação por prioridade operacional.
- Alerta automático ao abrir o sistema quando existem CNDs vencidas ou próximas do vencimento.
- Links clicáveis para portais externos.
- Importação de planilhas Excel.
- Exportação de relatórios em Excel.
- Geração de executável Windows com PyInstaller.

## Tecnologias

| Tecnologia | Uso no projeto |
| --- | --- |
| Python | Lógica da aplicação e regras de negócio |
| PySide6 | Interface gráfica desktop |
| SQLite | Persistência local dos dados |
| openpyxl | Importação e exportação de arquivos Excel |
| PyInstaller | Empacotamento como executável Windows |

## Arquitetura

```text
controle-cnds/
+-- desktop_app.py          # Aplicação desktop principal
+-- requirements.txt        # Dependências do projeto
+-- COMO_USAR_DESKTOP.md    # Guia de uso e empacotamento
+-- LICENSE                 # Licença MIT
+-- README.md               # Documentação principal
```

O banco `cnds.db` é criado automaticamente na primeira execução e não deve ser versionado, pois pode conter dados reais de empresas, CNPJs, responsáveis e links internos.

## Como Executar

Clone o repositório:

```powershell
git clone https://github.com/fernandocarlosbeltrame/controle-cnds.git
cd controle-cnds
```

Crie e ative um ambiente virtual:

```powershell
python -m venv .venv
.venv\Scripts\activate
```

Instale as dependências:

```powershell
pip install -r requirements.txt
```

Execute a aplicação:

```powershell
python desktop_app.py
```

## Gerar Executável Windows

```powershell
pyinstaller --onefile --windowed --name "Controle de CNDs" desktop_app.py
```

O executável será criado na pasta `dist/`.

## Modelo de Dados

O sistema armazena os seguintes campos principais:

| Campo | Descrição |
| --- | --- |
| CNPJ | Identificação da empresa |
| Razão Social | Nome empresarial |
| UF | Estado relacionado à certidão |
| Tipo de CND | Municipal, federal, trabalhista, FGTS ou estadual |
| Emissão | Data de emissão |
| Vencimento | Data de validade |
| Responsável | Pessoa responsável pelo acompanhamento |
| Link | URL do portal ou comprovante |

## Impacto

Este projeto demonstra aplicação prática de tecnologia em processos fiscais e administrativos:

- Redução de controles manuais em planilhas.
- Melhor visibilidade sobre certidões críticas.
- Priorização automática de vencimentos.
- Padronização de dados para acompanhamento fiscal.
- Base evolutiva para integração com bancos corporativos e dashboards.

## Roadmap

- Adicionar testes automatizados para regras de status e importação.
- Criar instalador Windows.
- Adicionar ícone e identidade visual do aplicativo.
- Implementar histórico de alterações.
- Evoluir persistência para PostgreSQL ou SQL Server em ambiente multiusuário.
- Criar dashboard executivo para indicadores de regularidade.

## Privacidade e Dados

Este repositório não deve incluir bancos locais, planilhas reais, arquivos exportados ou executáveis gerados. O arquivo `.gitignore` já bloqueia bancos SQLite, diretórios de relatórios, uploads, builds e artefatos locais.

## Licença

Distribuído sob a licença MIT. Consulte [LICENSE](LICENSE) para mais detalhes.
