# Guia de Uso - Controle de CNDs

Este guia descreve como executar a aplicação desktop, gerar um executável Windows e cuidar dos dados locais do sistema.

## Executar em Ambiente Python

No terminal, dentro da pasta do projeto:

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python desktop_app.py
```

Na primeira execução, o sistema cria automaticamente o banco `cnds.db` na pasta da aplicação.

## Principais Operações

- Cadastrar CNDs com CNPJ, razão social, UF, tipo, emissão, vencimento, responsável e link.
- Editar um cadastro selecionando a linha na tabela.
- Excluir registros selecionados.
- Pesquisar por CNPJ ou razão social.
- Filtrar por responsável e tipo de CND.
- Abrir links diretamente pela tabela.
- Importar planilhas Excel com dados de CNDs.
- Exportar relatório atualizado em Excel.

## Regras de Status

| Status | Regra |
| --- | --- |
| Vencida | Data de vencimento anterior à data atual |
| Alerta | Vencimento em até 30 dias |
| Regular | Vencimento superior a 30 dias |

## Gerar Executável

Instale as dependências do projeto:

```powershell
pip install -r requirements.txt
```

Gere o executável:

```powershell
pyinstaller --onefile --windowed --name "Controle de CNDs" desktop_app.py
```

O arquivo final será criado em `dist/Controle de CNDs.exe`.

## Dados Locais

O banco `cnds.db` fica junto da aplicação e pode conter informações sensíveis, como CNPJs, responsáveis e links. Por isso, ele não deve ser enviado ao GitHub.

Para uso individual, o banco local é suficiente. Para uso por várias pessoas, recomenda-se evoluir a solução para um banco central, como PostgreSQL ou SQL Server.
