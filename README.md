# Controle de CNDs

Sistema desktop para cadastro, acompanhamento e exportação de CNDs.

O projeto nasceu para substituir o controle manual em planilhas por uma aplicação simples, local e instalável, com banco SQLite e interface gráfica em Python.

## Funcionalidades

- Cadastro de CNDs direto no sistema
- Edição e exclusão de registros
- Busca por CNPJ ou Razão Social
- Filtro por responsável
- Filtro por tipo de CND
- Cálculo automático de status:
  - `Vencida`
  - `Alerta`
  - `Regular`
- Contagem de dias até o vencimento
- Ordenação por prioridade: vencidas, alerta e regulares
- Aviso automático ao abrir quando há CNDs vencidas ou em alerta
- Links clicáveis para abrir portais externos
- Importação de planilhas Excel preenchidas
- Exportação de relatório em Excel
- Geração de executável Windows com PyInstaller

## Tecnologias

- Python
- PySide6
- SQLite
- openpyxl
- PyInstaller

## Como Executar

Instale as dependências:

```powershell
pip install -r requirements.txt
```

Execute a versão desktop:

```powershell
python desktop_app.py
```

O banco `cnds.db` é criado automaticamente na primeira execução.

## Gerar Executável

```powershell
pyinstaller --onefile --windowed --name "Controle de CNDs" desktop_app.py
```

O arquivo será criado na pasta `dist`.

## Observação Sobre Dados

O arquivo `cnds.db` não é versionado no GitHub, pois pode conter dados reais de empresas, CNPJs, responsáveis e links.

Para compartilhar o sistema com outras pessoas, envie o executável e combine uma estratégia para o banco:

- banco local para uso individual;
- banco em pasta compartilhada para uso simples em equipe;
- banco central como SQL Server ou PostgreSQL para uma versão mais profissional.

## Licença

Este projeto está licenciado sob a licença MIT. Consulte o arquivo [LICENSE](LICENSE).

## Status do Projeto

Projeto em evolução. Próximos passos possíveis:

- ícone próprio;
- instalador Windows;
- tela de histórico;
- controle de usuários;
- banco central para múltiplas pessoas.
