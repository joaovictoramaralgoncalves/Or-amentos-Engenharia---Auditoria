# Orçamentos Engenharia - Auditoria

Scripts Python para consolidação e processamento de planilhas de orçamentos de engenharia.

## Scripts Disponíveis

### 1. `consolidar_planilhas_projetos.py`
Consolida planilhas de projetos da pasta "Planilhas projetos".

**Funcionalidades:**
- Identifica arquivos Excel que terminam com `- dt_medicoes` ou `- tabela_base`
- Agrupa arquivos por projeto (nome do arquivo sem o sufixo)
- Realiza JOIN cartesiano (1:N) entre as tabelas
- Remove linhas vazias automaticamente
- Gera dataframes consolidados por projeto
- Inclui barra de progresso e timer

**Uso:**
```bash
python consolidar_planilhas_projetos.py
```

### 2. `consolidar_bases_sinapi.py`
Consolida arquivos Excel da pasta "Bases SINAPI".

### 3. `consolidar_bases_sinapi_sintetico.py`
Consolida arquivos Excel da pasta "Bases SINAPI/composicao_sintetico".

### 4. `consolidar_bases_goinfra.py`
Consolida arquivos Excel da pasta "Bases GOINFRA".

## Requisitos

Instale as dependências:
```bash
pip install -r requirements.txt
```

## Estrutura de Pastas

- `Planilhas projetos/` - Contém as planilhas de projetos a serem consolidadas
- `Bases SINAPI/` - Contém as bases SINAPI
- `Bases GOINFRA/` - Contém as bases GOINFRA

## Notas

- Os arquivos Excel gerados não são versionados (veja `.gitignore`)
- Os scripts removem automaticamente linhas vazias dos arquivos lidos
- Todos os scripts incluem tratamento de erros e logs detalhados
