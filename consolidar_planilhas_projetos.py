"""
Script para consolidar planilhas de projetos da pasta "Planilhas projetos"

Este script:
1. Identifica arquivos Excel que terminam com "- dt_medicoes" ou "- tabela_base"
2. Agrupa arquivos por projeto (nome do arquivo sem o sufixo)
3. Para cada projeto, realiza um JOIN cartesiano (1:N):
   - Cada linha de "- dt_medicoes" é associada a todas as colunas de "- tabela_base"
   - A tabela "- tabela_base" é replicada para cada linha de "- dt_medicoes"
4. Gera um dataframe consolidado por projeto com nome "<nome_do_projeto> - consolidado"
"""

import pandas as pd
import os
import sys
import time
from pathlib import Path
from collections import defaultdict
from datetime import datetime, timedelta

# Tentar importar tqdm para barra de progresso
try:
    from tqdm import tqdm
    TQDM_AVAILABLE = True
except ImportError:
    TQDM_AVAILABLE = False
    # Criar uma classe dummy para quando tqdm não estiver disponível
    class tqdm:
        def __init__(self, iterable=None, total=None, desc=None, unit=None, **kwargs):
            self.iterable = iterable
            self.total = total
            self.desc = desc or ""
            self.unit = unit or ""
            self.n = 0
        def __iter__(self):
            return iter(self.iterable) if self.iterable else iter(range(self.total))
        def __enter__(self):
            return self
        def __exit__(self, *args):
            pass
        def update(self, n=1):
            self.n += n
        def set_description(self, desc):
            self.desc = desc
        def set_postfix(self, postfix_dict=None, **kwargs):
            # Método dummy - não faz nada quando tqdm não está disponível
            pass

# Configurar encoding para Windows
if sys.platform == 'win32':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')


def identificar_projetos(pasta_projetos):
    """
    Identifica os projetos e seus arquivos correspondentes.
    
    Args:
        pasta_projetos: Caminho para a pasta "Planilhas projetos"
        
    Returns:
        Dicionário com estrutura: {nome_projeto: {'dt_medicoes': caminho, 'tabela_base': caminho}}
    """
    pasta_path = Path(pasta_projetos)
    
    if not pasta_path.exists():
        raise FileNotFoundError(f"Pasta '{pasta_projetos}' não encontrada!")
    
    # Listar todos os arquivos Excel (.xlsx e .xlsm)
    arquivos_excel = list(pasta_path.glob("*.xlsx")) + list(pasta_path.glob("*.xlsm"))
    
    if not arquivos_excel:
        raise ValueError(f"Nenhum arquivo Excel encontrado na pasta '{pasta_projetos}'!")
    
    # Dicionário para agrupar arquivos por projeto
    projetos = defaultdict(dict)
    
    # Processar cada arquivo
    for arquivo in arquivos_excel:
        nome_arquivo = arquivo.stem  # Nome sem extensão
        
        # Verificar se termina com "- dt_medicoes" ou "- tabela_base"
        if nome_arquivo.endswith("- dt_medicoes"):
            # Extrair nome do projeto (remover sufixo)
            nome_projeto = nome_arquivo[:-len("- dt_medicoes")].strip()
            projetos[nome_projeto]['dt_medicoes'] = arquivo
            
        elif nome_arquivo.endswith("- tabela_base"):
            # Extrair nome do projeto (remover sufixo)
            nome_projeto = nome_arquivo[:-len("- tabela_base")].strip()
            projetos[nome_projeto]['tabela_base'] = arquivo
    
    # Filtrar apenas projetos que têm ambos os arquivos
    projetos_completos = {}
    for nome_projeto, arquivos in projetos.items():
        if 'dt_medicoes' in arquivos and 'tabela_base' in arquivos:
            projetos_completos[nome_projeto] = arquivos
        else:
            arquivos_faltando = []
            if 'dt_medicoes' not in arquivos:
                arquivos_faltando.append("'- dt_medicoes'")
            if 'tabela_base' not in arquivos:
                arquivos_faltando.append("'- tabela_base'")
            print(f"AVISO: Projeto '{nome_projeto}' não possui {', '.join(arquivos_faltando)} - será ignorado")
    
    return projetos_completos


def ler_planilha_excel(caminho_arquivo, nome_arquivo_debug=""):
    """
    Lê uma planilha Excel, tentando diferentes engines se necessário.
    Remove linhas vazias automaticamente após a leitura e para na primeira
    linha completamente vazia encontrada após dados válidos.
    
    Args:
        caminho_arquivo: Caminho para o arquivo Excel
        nome_arquivo_debug: Nome do arquivo para debug (opcional)
        
    Returns:
        DataFrame com os dados da planilha (sem linhas vazias)
    """
    nome_arquivo = nome_arquivo_debug or os.path.basename(caminho_arquivo)
    print(f"    [DEBUG] Lendo arquivo: {nome_arquivo}")
    
    try:
        # Tentar com openpyxl primeiro (para .xlsx)
        print(f"    [DEBUG] Tentando ler com openpyxl...")
        df = pd.read_excel(caminho_arquivo, engine='openpyxl')
        print(f"    [DEBUG] Arquivo lido com openpyxl - Linhas brutas: {len(df)}, Colunas: {len(df.columns)}")
    except Exception as e1:
        try:
            # Tentar com xlrd (para .xls)
            print(f"    [DEBUG] openpyxl falhou, tentando xlrd...")
            df = pd.read_excel(caminho_arquivo, engine='xlrd')
            print(f"    [DEBUG] Arquivo lido com xlrd - Linhas brutas: {len(df)}, Colunas: {len(df.columns)}")
        except Exception as e2:
            try:
                # Tentar sem especificar engine
                print(f"    [DEBUG] xlrd falhou, tentando engine padrão...")
                df = pd.read_excel(caminho_arquivo)
                print(f"    [DEBUG] Arquivo lido com engine padrão - Linhas brutas: {len(df)}, Colunas: {len(df.columns)}")
            except Exception as e3:
                print(f"    [DEBUG] ERRO ao ler arquivo: {str(e1)} | {str(e2)} | {str(e3)}")
                raise Exception(f"Erro ao ler arquivo: {str(e1)} | {str(e2)} | {str(e3)}")
    
    # Encontrar onde os dados realmente terminam
    # Parar na primeira linha completamente vazia após encontrar dados válidos
    print(f"    [DEBUG] Procurando fim dos dados válidos...")
    df_antes_fim = len(df)
    df = encontrar_fim_dos_dados(df, nome_arquivo)
    df_apos_fim = len(df)
    print(f"    [DEBUG] Após encontrar fim dos dados: {df_antes_fim} -> {df_apos_fim} linhas (removidas {df_antes_fim - df_apos_fim} linhas vazias no final)")
    
    # Remover linhas vazias restantes
    print(f"    [DEBUG] Removendo linhas vazias restantes...")
    df_antes_limpeza = len(df)
    df = remover_linhas_vazias(df, nome_arquivo)
    df_apos_limpeza = len(df)
    print(f"    [DEBUG] Após remover linhas vazias: {df_antes_limpeza} -> {df_apos_limpeza} linhas (removidas {df_antes_limpeza - df_apos_limpeza} linhas)")
    
    print(f"    [DEBUG] Resultado final: {len(df)} linhas válidas, {len(df.columns)} colunas")
    
    return df


def encontrar_fim_dos_dados(df, nome_arquivo_debug=""):
    """
    Encontra onde os dados realmente terminam no DataFrame.
    Para na primeira linha completamente vazia encontrada após dados válidos.
    Remove também linhas vazias consecutivas no final.
    
    Args:
        df: DataFrame a ser processado
        nome_arquivo_debug: Nome do arquivo para debug (opcional)
        
    Returns:
        DataFrame cortado no fim dos dados válidos
    """
    if df.empty:
        print(f"      [DEBUG] DataFrame vazio, retornando vazio")
        return df
    
    # Função para verificar se um valor é válido
    def valor_valido(valor):
        if pd.isna(valor):
            return False
        try:
            valor_str = str(valor).strip()
            if not valor_str or valor_str.lower() in ['nan', 'none', 'null', '']:
                return False
            if valor_str.isspace():
                return False
            return True
        except:
            return False
    
    # Função para verificar se uma linha está completamente vazia
    def linha_completamente_vazia(row):
        return not any(valor_valido(val) for val in row)
    
    # Encontrar o último índice com dados válidos
    # Parar quando encontrar linhas completamente vazias consecutivas após dados válidos
    ultimo_indice_valido = None
    encontrou_dados = False
    linhas_vazias_consecutivas = 0
    max_linhas_vazias_permitidas = 2  # Permitir até 2 linhas vazias consecutivas antes de parar
    
    for idx in df.index:
        linha = df.loc[idx]
        
        if linha_completamente_vazia(linha):
            if encontrou_dados:
                # Se já encontrou dados antes, contar linhas vazias consecutivas
                linhas_vazias_consecutivas += 1
                if linhas_vazias_consecutivas > max_linhas_vazias_permitidas:
                    # Parar quando encontrar muitas linhas vazias consecutivas
                    break
            # Se ainda não encontrou dados, continuar procurando
            continue
        else:
            # Encontrou dados válidos
            encontrou_dados = True
            linhas_vazias_consecutivas = 0  # Resetar contador
            ultimo_indice_valido = idx
    
    # Se encontrou um índice válido, manter apenas até ele
    if ultimo_indice_valido is not None:
        print(f"      [DEBUG] Último índice válido encontrado: {ultimo_indice_valido} (de {len(df)-1} total)")
        df = df.loc[:ultimo_indice_valido].reset_index(drop=True)
        print(f"      [DEBUG] DataFrame cortado: {len(df)} linhas mantidas")
    elif not encontrou_dados:
        # Se não encontrou nenhum dado válido, retornar DataFrame vazio
        print(f"      [DEBUG] Nenhum dado válido encontrado, retornando DataFrame vazio")
        return pd.DataFrame()
    else:
        print(f"      [DEBUG] Mantendo todas as linhas (nenhuma linha vazia encontrada após dados)")
    
    return df


def remover_linhas_vazias(df, nome_arquivo_debug=""):
    """
    Remove linhas completamente vazias de um DataFrame.
    Uma linha é considerada vazia se todos os valores são NaN ou strings vazias.
    
    Args:
        df: DataFrame a ser processado
        nome_arquivo_debug: Nome do arquivo para debug (opcional)
        
    Returns:
        DataFrame sem linhas vazias
    """
    if df.empty:
        print(f"      [DEBUG] DataFrame vazio, nada a remover")
        return df
    
    # Criar uma cópia para não modificar o original
    df_limpo = df.copy()
    
    # Primeiro, remover linhas onde todos os valores são NaN
    df_limpo = df_limpo.dropna(how='all')
    
    if df_limpo.empty:
        return df_limpo
    
    # Criar uma função para verificar se um valor é válido (não vazio)
    def valor_valido(valor):
        if pd.isna(valor):
            return False
        # Converter para string e verificar
        try:
            valor_str = str(valor).strip()
            # Verificar se é string vazia ou valores inválidos
            if not valor_str or valor_str.lower() in ['nan', 'none', 'null', '']:
                return False
            # Verificar se é apenas espaços
            if valor_str.isspace():
                return False
            return True
        except:
            return False
    
    # Para cada linha, verificar se tem pelo menos um valor válido
    # Usar apply com axis=1 para verificar cada linha
    mask_linhas_validas = df_limpo.apply(
        lambda row: any(valor_valido(val) for val in row), 
        axis=1
    )
    
    # Manter apenas linhas que têm pelo menos um valor válido
    linhas_antes = len(df_limpo)
    df_limpo = df_limpo[mask_linhas_validas].reset_index(drop=True)
    linhas_apos = len(df_limpo)
    linhas_removidas = linhas_antes - linhas_apos
    
    if linhas_removidas > 0:
        print(f"      [DEBUG] Removidas {linhas_removidas} linhas vazias ({linhas_antes} -> {linhas_apos})")
    else:
        print(f"      [DEBUG] Nenhuma linha vazia encontrada para remover")
    
    return df_limpo


def consolidar_projeto(nome_projeto, caminho_dt_medicoes, caminho_tabela_base):
    """
    Consolida os arquivos de um projeto realizando JOIN cartesiano.
    
    Args:
        nome_projeto: Nome do projeto
        caminho_dt_medicoes: Caminho para o arquivo "- dt_medicoes"
        caminho_tabela_base: Caminho para o arquivo "- tabela_base"
        
    Returns:
        DataFrame consolidado
    """
    print(f"\nProcessando projeto: {nome_projeto}")
    print(f"  - dt_medicoes: {os.path.basename(caminho_dt_medicoes)}")
    print(f"  - tabela_base: {os.path.basename(caminho_tabela_base)}")
    
    # Ler os arquivos (já remove linhas vazias automaticamente)
    try:
        # Ler sem remover vazias primeiro para mostrar a contagem original
        try:
            df_dt_medicoes_raw = pd.read_excel(caminho_dt_medicoes, engine='openpyxl')
        except:
            try:
                df_dt_medicoes_raw = pd.read_excel(caminho_dt_medicoes, engine='xlrd')
            except:
                df_dt_medicoes_raw = pd.read_excel(caminho_dt_medicoes)
        
        try:
            df_tabela_base_raw = pd.read_excel(caminho_tabela_base, engine='openpyxl')
        except:
            try:
                df_tabela_base_raw = pd.read_excel(caminho_tabela_base, engine='xlrd')
            except:
                df_tabela_base_raw = pd.read_excel(caminho_tabela_base)
        
        print(f"  - Linhas em dt_medicoes (lidas do arquivo): {len(df_dt_medicoes_raw)}")
        print(f"  - Linhas em tabela_base (lidas do arquivo): {len(df_tabela_base_raw)}")
        
        # Agora ler com remoção de linhas vazias
        print(f"\n  [DEBUG] === Processando dt_medicoes ===")
        df_dt_medicoes = ler_planilha_excel(caminho_dt_medicoes, "dt_medicoes")
        print(f"\n  [DEBUG] === Processando tabela_base ===")
        df_tabela_base = ler_planilha_excel(caminho_tabela_base, "tabela_base")
        
    except Exception as e:
        print(f"  ERRO ao ler arquivos: {str(e)}")
        return None
    
    print(f"\n  [RESUMO] === Resumo após processamento ===")
    print(f"  - Linhas em dt_medicoes (após remover vazias): {len(df_dt_medicoes)}")
    print(f"  - Linhas em tabela_base (após remover vazias): {len(df_tabela_base)}")
    print(f"  - Colunas em dt_medicoes: {len(df_dt_medicoes.columns)}")
    print(f"  - Colunas em tabela_base: {len(df_tabela_base.columns)}")
    print(f"  - Primeiras 3 colunas dt_medicoes: {list(df_dt_medicoes.columns[:3])}")
    print(f"  - Primeiras 3 colunas tabela_base: {list(df_tabela_base.columns[:3])}")
    
    # Mostrar amostra das primeiras linhas
    if len(df_dt_medicoes) > 0:
        print(f"\n  [AMOSTRA] Primeira linha dt_medicoes:")
        print(f"    {df_dt_medicoes.iloc[0].to_dict()}")
    if len(df_tabela_base) > 0:
        print(f"\n  [AMOSTRA] Primeira linha tabela_base:")
        print(f"    {df_tabela_base.iloc[0].to_dict()}")
    
    # Verificar se há dados
    if df_dt_medicoes.empty:
        print(f"  AVISO: Arquivo dt_medicoes está vazio após remover linhas vazias!")
        return None
    
    if df_tabela_base.empty:
        print(f"  AVISO: Arquivo tabela_base está vazio após remover linhas vazias!")
        return None
    
    # Realizar JOIN cartesiano (1:N)
    # Cada linha de dt_medicoes será associada a todas as colunas de tabela_base
    # A tabela_base será replicada para cada linha de dt_medicoes
    
    # Salvar nomes originais das colunas antes do merge
    colunas_tabela_base_orig = list(df_tabela_base.columns)
    colunas_dt_medicoes_orig = list(df_dt_medicoes.columns)
    
    # Criar cópias para não modificar os originais
    df_dt_medicoes = df_dt_medicoes.copy()
    df_tabela_base = df_tabela_base.copy()
    
    # Adicionar chave temporária em ambos os dataframes para fazer o cross join
    df_dt_medicoes['_chave_temp'] = 1
    df_tabela_base['_chave_temp'] = 1
    
    # Realizar merge cartesiano usando a chave temporária
    # Isso cria todas as combinações possíveis entre as linhas das duas tabelas
    df_consolidado = pd.merge(
        df_tabela_base,
        df_dt_medicoes,
        on='_chave_temp',
        how='outer',
        suffixes=('', '_dt_medicoes')
    )
    
    # Remover a chave temporária
    df_consolidado = df_consolidado.drop(columns=['_chave_temp'])
    
    # Reordenar colunas: primeiro tabela_base, depois dt_medicoes
    # Identificar colunas de cada tabela no resultado
    colunas_tabela_base_final = [col for col in df_consolidado.columns 
                                  if col in colunas_tabela_base_orig and not col.endswith('_dt_medicoes')]
    colunas_dt_medicoes_final = [col for col in df_consolidado.columns 
                                  if col.endswith('_dt_medicoes') or 
                                  (col in colunas_dt_medicoes_orig and col not in colunas_tabela_base_orig)]
    
    # Remover sufixo das colunas de dt_medicoes para manter nomes originais
    renomear_dict = {col: col.replace('_dt_medicoes', '') for col in colunas_dt_medicoes_final if col.endswith('_dt_medicoes')}
    if renomear_dict:
        df_consolidado = df_consolidado.rename(columns=renomear_dict)
        # Atualizar lista após renomeação
        colunas_dt_medicoes_final = [col.replace('_dt_medicoes', '') if col.endswith('_dt_medicoes') else col 
                                      for col in colunas_dt_medicoes_final]
    
    # Reordenar: primeiro tabela_base, depois dt_medicoes
    colunas_finais = colunas_tabela_base_final + colunas_dt_medicoes_final
    # Garantir que todas as colunas estejam incluídas (caso haja alguma que não foi identificada)
    colunas_restantes = [col for col in df_consolidado.columns if col not in colunas_finais]
    colunas_finais = colunas_tabela_base_final + colunas_restantes + colunas_dt_medicoes_final
    df_consolidado = df_consolidado[colunas_finais]
    
    print(f"  - Linhas no consolidado: {len(df_consolidado):,}")
    print(f"  - Colunas no consolidado: {len(df_consolidado.columns)}")
    
    # Verificar se o resultado está correto
    if len(df_consolidado) != len(df_dt_medicoes) * len(df_tabela_base):
        print(f"  AVISO: Número de linhas não corresponde ao esperado!")
        print(f"    Esperado: {len(df_dt_medicoes)} * {len(df_tabela_base)} = {len(df_dt_medicoes) * len(df_tabela_base)}")
        print(f"    Obtido: {len(df_consolidado)}")
    
    return df_consolidado


def consolidar_planilhas_projetos(pasta_projetos="Planilhas projetos"):
    """
    Consolida todas as planilhas de projetos.
    
    Args:
        pasta_projetos: Caminho para a pasta "Planilhas projetos"
        
    Returns:
        Dicionário com dataframes consolidados: {nome_projeto: dataframe}
    """
    inicio_total = time.time()
    
    print("=" * 60)
    print("CONSOLIDAÇÃO DE PLANILHAS DE PROJETOS")
    print("=" * 60)
    print(f"Início: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    # Identificar projetos
    print(f"\nIdentificando projetos na pasta '{pasta_projetos}'...")
    projetos = identificar_projetos(pasta_projetos)
    
    if not projetos:
        raise ValueError("Nenhum projeto completo encontrado (arquivos com '- dt_medicoes' e '- tabela_base')!")
    
    print(f"\nEncontrados {len(projetos)} projeto(s) completo(s):")
    for nome_projeto in projetos.keys():
        print(f"  - {nome_projeto}")
    
    # Consolidar cada projeto com barra de progresso
    dataframes_consolidados = {}
    
    print(f"\nProcessando {len(projetos)} projeto(s)...")
    with tqdm(total=len(projetos), desc="Consolidando projetos", unit="projeto") as pbar:
        for idx, (nome_projeto, arquivos) in enumerate(projetos.items(), 1):
            inicio_projeto = time.time()
            pbar.set_description(f"Processando: {nome_projeto}")
            
            df_consolidado = consolidar_projeto(
                nome_projeto,
                arquivos['dt_medicoes'],
                arquivos['tabela_base']
            )
            
            if df_consolidado is not None:
                # Nome do dataframe consolidado
                nome_consolidado = f"{nome_projeto} - consolidado"
                dataframes_consolidados[nome_consolidado] = df_consolidado
                tempo_projeto = time.time() - inicio_projeto
                pbar.set_postfix({"Status": "OK", "Tempo": f"{tempo_projeto:.1f}s"})
                print(f"  [OK] Projeto '{nome_projeto}' consolidado em {tempo_projeto:.2f}s")
            else:
                pbar.set_postfix({"Status": "ERRO"})
                print(f"  [ERRO] Erro ao consolidar projeto '{nome_projeto}'")
            
            pbar.update(1)
    
    tempo_total = time.time() - inicio_total
    print(f"\n{'=' * 60}")
    print(f"Consolidação concluída em {tempo_total:.2f}s ({timedelta(seconds=int(tempo_total))})")
    print(f"{'=' * 60}")
    
    return dataframes_consolidados


def salvar_dataframes(dataframes_consolidados, pasta_saida=None):
    """
    Salva os dataframes consolidados em arquivos Excel.
    
    Args:
        dataframes_consolidados: Dicionário com dataframes consolidados
        pasta_saida: Pasta onde salvar os arquivos (None = mesma pasta do script)
    """
    if not dataframes_consolidados:
        print("\nNenhum dataframe para salvar!")
        return
    
    if pasta_saida is None:
        pasta_saida = Path.cwd()
    else:
        pasta_saida = Path(pasta_saida)
        pasta_saida.mkdir(parents=True, exist_ok=True)
    
    inicio_salvamento = time.time()
    
    print("\n" + "=" * 60)
    print("SALVANDO DATAFRAMES CONSOLIDADOS")
    print("=" * 60)
    
    arquivos_salvos = []
    
    with tqdm(total=len(dataframes_consolidados), desc="Salvando arquivos", unit="arquivo") as pbar:
        for nome_consolidado, df in dataframes_consolidados.items():
            # Criar nome do arquivo (remover caracteres inválidos para Windows)
            nome_arquivo = nome_consolidado.replace('\\', '_').replace('/', '_').replace(':', '_')
            nome_arquivo = nome_arquivo.replace('?', '_').replace('*', '_').replace('"', '_')
            nome_arquivo = nome_arquivo.replace('<', '_').replace('>', '_').replace('|', '_')
            nome_arquivo = f"{nome_arquivo}.xlsx"
            
            caminho_arquivo = pasta_saida / nome_arquivo
            
            inicio_arquivo = time.time()
            pbar.set_description(f"Salvando: {nome_arquivo[:30]}...")
            
            try:
                print(f"\nSalvando: {nome_arquivo}")
                print(f"  - Linhas: {len(df):,}")
                print(f"  - Colunas: {len(df.columns)}")
                
                # Limpar dados problemáticos antes de salvar
                import numpy as np
                df_limpo = df.replace([np.inf, -np.inf], None)
                
                # Garantir que os nomes das colunas sejam válidos para Excel
                novos_nomes = []
                for col in df_limpo.columns:
                    nome = str(col)
                    # Remover caracteres inválidos para Excel
                    nome = nome.replace('\\', '_').replace('/', '_').replace('?', '_')
                    nome = nome.replace('*', '_').replace('[', '_').replace(']', '_')
                    nome = nome.replace(':', '_').replace('"', '_')
                    # Limitar tamanho (Excel tem limite de 31 caracteres)
                    if len(nome) > 31:
                        nome = nome[:31]
                    novos_nomes.append(nome)
                df_limpo.columns = novos_nomes
                
                # Salvar arquivo
                with pd.ExcelWriter(caminho_arquivo, engine='openpyxl') as writer:
                    df_limpo.to_excel(writer, index=False, sheet_name='Dados')
                
                tempo_arquivo = time.time() - inicio_arquivo
                arquivos_salvos.append(caminho_arquivo)
                pbar.set_postfix({"Status": "OK", "Tempo": f"{tempo_arquivo:.1f}s"})
                print(f"  [OK] Arquivo salvo em {tempo_arquivo:.2f}s: {caminho_arquivo}")
                
            except Exception as e:
                tempo_arquivo = time.time() - inicio_arquivo
                pbar.set_postfix({"Status": "ERRO"})
                print(f"  [ERRO] ERRO ao salvar {nome_arquivo} (após {tempo_arquivo:.2f}s): {str(e)}")
                import traceback
                traceback.print_exc()
            
            pbar.update(1)
    
    tempo_total_salvamento = time.time() - inicio_salvamento
    print(f"\n{'=' * 60}")
    print(f"RESUMO: {len(arquivos_salvos)} arquivo(s) salvo(s) com sucesso!")
    print(f"Tempo total de salvamento: {tempo_total_salvamento:.2f}s ({timedelta(seconds=int(tempo_total_salvamento))})")
    print(f"{'=' * 60}")


if __name__ == "__main__":
    inicio_execucao = time.time()
    
    try:
        # Executar consolidação
        dataframes_consolidados = consolidar_planilhas_projetos()
        
        if not dataframes_consolidados:
            print("\nNenhum dataframe foi consolidado com sucesso!")
        else:
            # Salvar dataframes
            salvar_dataframes(dataframes_consolidados)
            
            # Mostrar prévia dos resultados
            print("\n" + "=" * 60)
            print("PRÉVIA DOS DATAFRAMES CONSOLIDADOS")
            print("=" * 60)
            
            for nome_consolidado, df in dataframes_consolidados.items():
                print(f"\n{nome_consolidado}:")
                print(f"  - Linhas: {len(df):,}")
                print(f"  - Colunas: {len(df.columns)}")
                print(f"  - Primeiras colunas: {list(df.columns[:5])}...")
                print(f"\n  Primeiras linhas:")
                print(df.head(3).to_string())
                print("\n" + "-" * 60)
        
        tempo_total_execucao = time.time() - inicio_execucao
        print(f"\n{'=' * 60}")
        print(f"EXECUÇÃO CONCLUÍDA")
        print(f"Tempo total: {tempo_total_execucao:.2f}s ({timedelta(seconds=int(tempo_total_execucao))})")
        print(f"Fim: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"{'=' * 60}")
        
    except Exception as e:
        tempo_total_execucao = time.time() - inicio_execucao
        print(f"\n{'=' * 60}")
        print(f"ERRO após {tempo_total_execucao:.2f}s: {str(e)}")
        print(f"{'=' * 60}")
        import traceback
        traceback.print_exc()
