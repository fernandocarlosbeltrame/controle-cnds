# Controle de CNDs - Versão Desktop

## Executar no Python

No terminal, dentro da pasta do projeto:

```powershell
pip install PySide6 openpyxl
python desktop_app.py
```

O sistema cria o banco `cnds.db` automaticamente na primeira execução.

## O que esta versão já faz

- Cadastrar CND direto no sistema
- Editar um cadastro clicando na linha da tabela
- Excluir uma CND selecionada
- Buscar por CNPJ ou Razão Social
- Filtrar por responsável
- Filtrar por tipo de CND
- Abrir links clicando na coluna `Link`
- Calcular status automaticamente:
  - `Vencida`: vencimento anterior à data atual
  - `Alerta`: vence em até 30 dias
  - `Regular`: vence em mais de 30 dias
- Ordenar automaticamente por prioridade: vencidas, alerta e regulares
- Avisar ao abrir quando existirem CNDs vencidas ou em alerta
- Importar planilha Excel preenchida
- Exportar relatório em Excel

## Gerar executável Windows

Instale as dependências:

```powershell
pip install PySide6 openpyxl pyinstaller
```

Gere o `.exe`:

```powershell
pyinstaller --onefile --windowed --name "Controle de CNDs" desktop_app.py
```

O executável será criado na pasta `dist`.

Na versão executável, o banco `cnds.db` fica na mesma pasta do `.exe`.

## Sobre compartilhamento

Se cada pessoa usar o sistema no próprio computador, cada uma terá seu próprio banco `cnds.db`.

Se todas precisarem acessar os mesmos dados, o ideal é usar um banco central. Para uma primeira etapa, dá para colocar o `cnds.db` em uma pasta de rede compartilhada. Para uma versão mais profissional, o melhor caminho é SQL Server ou PostgreSQL.
