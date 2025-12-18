"""
Script para consolidar arquivos Excel da pasta "Bases GOINFRA"

Este script:
1. Lê todos os arquivos Excel na pasta "Bases GOINFRA"
2. Para cada arquivo:
   - Extrai os últimos 7 caracteres da célula S5
   - Cria uma nova coluna com esse valor
   - Remove as 7 primeiras linhas
   - Remove a última linha
3. Consolida tudo em um único dataframe
4. Remove todas as colunas em branco
5. Renomeia as colunas remanescentes com nomes padronizados:
   - Código
   - Auxiliar
   - Serviço Unidade
   - Material
   - Mão-de-obra
   - Total
"""

import pandas as pd
import os
from pathlib import Path

def ler_celula_s5(caminho_arquivo):
    """
    Lê o valor da célula S5 do arquivo Excel.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        
    Returns:
        Valor da célula S5 como string ou None
    """
    valor_s5 = None
    
    # Método 1: Tentar com openpyxl (para .xlsx e alguns .xls)
    try:
        from openpyxl import load_workbook
        wb = load_workbook(caminho_arquivo, data_only=True, read_only=True)
        ws = wb.active
        valor_s5 = ws['S5'].value
        wb.close()
        if valor_s5 is not None:
            return str(valor_s5)
    except:
        pass
    
    # Método 2: Tentar com xlrd (para .xls antigos)
    try:
        import xlrd
        wb = xlrd.open_workbook(caminho_arquivo)
        sheet = wb.sheet_by_index(0)
        # Linha 4 (0-indexed), coluna S = 18 (0-indexed)
        if sheet.nrows > 4 and sheet.ncols > 18:
            valor_s5 = sheet.cell_value(4, 18)
            if valor_s5 is not None:
                return str(valor_s5)
    except:
        pass
    
    # Método 3: Ler com pandas e acessar célula específica
    try:
        # Ler apenas as primeiras linhas para acessar S5
        df_temp = pd.read_excel(caminho_arquivo, nrows=5, header=None, engine='xlrd')
        if len(df_temp) > 4 and len(df_temp.columns) > 18:
            valor_s5 = df_temp.iloc[4, 18]
            if pd.notna(valor_s5):
                return str(valor_s5)
    except:
        try:
            df_temp = pd.read_excel(caminho_arquivo, nrows=5, header=None, engine='openpyxl')
            if len(df_temp) > 4 and len(df_temp.columns) > 18:
                valor_s5 = df_temp.iloc[4, 18]
                if pd.notna(valor_s5):
                    return str(valor_s5)
        except:
            pass
    
    return None


def processar_arquivo_excel(caminho_arquivo):
    """
    Processa um arquivo Excel individual conforme as especificações.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        
    Returns:
        DataFrame processado ou None em caso de erro
    """
    try:
        # Ler a célula S5 antes de processar o dataframe completo
        valor_s5 = ler_celula_s5(caminho_arquivo)
        
        if valor_s5 is None:
            print(f"AVISO: Não foi possível ler a célula S5 do arquivo {os.path.basename(caminho_arquivo)}")
            valor_s5 = ""
        
        # Extrair os últimos 7 caracteres
        ultimos_7_chars = valor_s5[-7:] if len(valor_s5) >= 7 else valor_s5
        
        # Ler o arquivo Excel completo
        # Tenta diferentes engines para compatibilidade com .xls e .xlsx
        try:
            df = pd.read_excel(caminho_arquivo, engine='xlrd', header=None)
        except:
            try:
                df = pd.read_excel(caminho_arquivo, engine='openpyxl', header=None)
            except:
                df = pd.read_excel(caminho_arquivo, header=None)
        
        # 2. Remover as 7 primeiras linhas
        if len(df) > 7:
            df = df.iloc[7:].reset_index(drop=True)
        else:
            print(f"AVISO: Arquivo {caminho_arquivo} tem menos de 7 linhas")
            return None
        
        # 3. Remover a última linha
        if len(df) > 0:
            df = df.iloc[:-1].reset_index(drop=True)
        else:
            print(f"AVISO: Arquivo {caminho_arquivo} ficou vazio após remover as 7 primeiras linhas")
            return None
        
        # 4. Criar nova coluna com o valor extraído
        df['Codigo_Arquivo'] = ultimos_7_chars
        
        # Adicionar nome do arquivo para rastreabilidade
        nome_arquivo = os.path.basename(caminho_arquivo)
        df['Nome_Arquivo'] = nome_arquivo
        
        print(f"✓ Processado: {nome_arquivo} - Código extraído: {ultimos_7_chars}")
        
        return df
        
    except Exception as e:
        print(f"ERRO ao processar {caminho_arquivo}: {str(e)}")
        return None


def consolidar_bases_goinfra(pasta_base="Bases GOINFRA"):
    """
    Consolida todos os arquivos Excel da pasta "Bases GOINFRA".
    
    Args:
        pasta_base: Caminho para a pasta "Bases GOINFRA"
        
    Returns:
        DataFrame consolidado
    """
    # Verificar se a pasta existe
    pasta_path = Path(pasta_base)
    if not pasta_path.exists():
        raise FileNotFoundError(f"Pasta '{pasta_base}' não encontrada!")
    
    # Listar todos os arquivos Excel (.xls, .xlsx, .xlsm)
    arquivos_excel = []
    for ext in ['*.xls', '*.xlsx', '*.xlsm']:
        arquivos_excel.extend(pasta_path.glob(ext))
    
    if not arquivos_excel:
        raise ValueError(f"Nenhum arquivo Excel encontrado na pasta '{pasta_base}'!")
    
    print(f"Encontrados {len(arquivos_excel)} arquivo(s) Excel para processar.\n")
    
    # Processar cada arquivo
    dataframes = []
    for arquivo in arquivos_excel:
        df_processado = processar_arquivo_excel(arquivo)
        if df_processado is not None:
            dataframes.append(df_processado)
    
    if not dataframes:
        raise ValueError("Nenhum arquivo foi processado com sucesso!")
    
    # ETAPA 1: Consolidar TODOS os dataframes primeiro (sem renomear colunas ainda)
    df_consolidado = pd.concat(dataframes, ignore_index=True)
    
    print(f"\n✓ Consolidação inicial concluída!")
    print(f"  Total de linhas: {len(df_consolidado)}")
    print(f"  Total de colunas antes da limpeza: {len(df_consolidado.columns)}")
    
    # Separar colunas de metadados das colunas de dados
    colunas_metadados = ['Codigo_Arquivo', 'Nome_Arquivo']
    colunas_dados = [col for col in df_consolidado.columns if col not in colunas_metadados]
    
    # ETAPA 2: Remover colunas em branco APÓS ter o dataframe completo consolidado
    # (colunas onde todas as células são NaN/vazias ou strings vazias)
    df_dados = df_consolidado[colunas_dados].copy()
    
    # Função para verificar se uma coluna está completamente vazia
    def coluna_vazia(serie):
        """Verifica se uma coluna está completamente vazia (NaN, None, strings vazias)"""
        # Verificar se todos os valores são NaN
        if serie.isna().all():
            return True
        # Verificar se todos os valores são strings vazias ou espaços em branco
        if serie.dtype == 'object':
            # Converter para string e verificar se são vazias
            serie_str = serie.astype(str)
            # Considerar NaN como string 'nan' e strings vazias
            valores_nao_vazios = serie_str[(serie_str != 'nan') & (serie_str != 'None') & (serie_str.str.strip() != '')]
            return len(valores_nao_vazios) == 0
        return False
    
    # Identificar colunas vazias
    colunas_vazias = []
    for col in df_dados.columns:
        if coluna_vazia(df_dados[col]):
            colunas_vazias.append(col)
    
    # Remover colunas vazias
    if colunas_vazias:
        df_dados = df_dados.drop(columns=colunas_vazias)
        print(f"  Removidas {len(colunas_vazias)} coluna(s) em branco")
    else:
        print(f"  Nenhuma coluna em branco encontrada")
    
    # ETAPA 3: Renomear as colunas remanescentes APÓS remover colunas vazias
    nomes_colunas = ['Código', 'Auxiliar', 'Serviço Unidade', 'Material', 'Mão-de-obra', 'Total']
    
    # Verificar se temos o número correto de colunas
    num_colunas_restantes = len(df_dados.columns)
    if num_colunas_restantes > len(nomes_colunas):
        print(f"  AVISO: {num_colunas_restantes} colunas encontradas, mas apenas {len(nomes_colunas)} nomes fornecidos.")
        print(f"  Usando os primeiros {len(nomes_colunas)} nomes e mantendo as demais colunas com nomes originais.")
        # Usar os nomes fornecidos para as primeiras colunas
        mapeamento = {df_dados.columns[i]: nomes_colunas[i] for i in range(min(len(nomes_colunas), num_colunas_restantes))}
    elif num_colunas_restantes < len(nomes_colunas):
        print(f"  AVISO: Apenas {num_colunas_restantes} colunas encontradas, mas {len(nomes_colunas)} nomes fornecidos.")
        print(f"  Usando apenas os primeiros {num_colunas_restantes} nomes.")
        # Usar apenas os nomes necessários
        mapeamento = {df_dados.columns[i]: nomes_colunas[i] for i in range(num_colunas_restantes)}
    else:
        # Número exato de colunas
        mapeamento = {df_dados.columns[i]: nomes_colunas[i] for i in range(num_colunas_restantes)}
    
    # Aplicar renomeação
    df_dados = df_dados.rename(columns=mapeamento)
    
    # Recombinar com colunas de metadados
    df_consolidado = pd.concat([df_dados, df_consolidado[colunas_metadados]], axis=1)
    
    print(f"  Total de colunas após limpeza e renomeação: {len(df_consolidado.columns)}")
    print(f"  Colunas finais: {list(df_consolidado.columns)}")
    
    return df_consolidado


if __name__ == "__main__":
    # Executar a consolidação
    try:
        df_final = consolidar_bases_goinfra()
        
        # Salvar o resultado em um arquivo Excel
        arquivo_saida = "Bases_GOINFRA_Consolidado.xlsx"
        df_final.to_excel(arquivo_saida, index=False, engine='openpyxl')
        print(f"\n✓ DataFrame consolidado salvo em: {arquivo_saida}")
        
        # Mostrar informações do dataframe
        print("\n" + "="*50)
        print("PRÉVIA DO DATAFRAME CONSOLIDADO")
        print("="*50)
        print(f"\nPrimeiras linhas:")
        print(df_final.head())
        print(f"\nInformações do DataFrame:")
        print(df_final.info())
        print(f"\nColunas: {list(df_final.columns)}")
        
    except Exception as e:
        print(f"\nERRO: {str(e)}")
        import traceback
        traceback.print_exc()

