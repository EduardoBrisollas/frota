import pandas as pd
import glob
import os
import re
import unicodedata

# Caminhos locais configurados para o diretório do script
DIRETORIO_DO_SCRIPT = os.path.dirname(os.path.abspath(__file__))
PASTA_DADOS = os.path.join(DIRETORIO_DO_SCRIPT, "dados_frota")


def normalize_text(value):
    if pd.isna(value):
        return ""
    text = str(value).strip().upper()
    return unicodedata.normalize('NFD', text).encode('ascii', 'ignore').decode('ascii')


def escolher_engine(caminho_arquivo):
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    return "xlrd" if ext == ".xls" else "openpyxl"

MESES_MAPA = {
    'JAN': '01', 'JANEIRO': '01',
    'FEB': '02', 'FEV': '02', 'FEVEREIRO': '02',
    'MAR': '03', 'MARCO': '03', 'MARÇO': '03',
    'APR': '04', 'ABR': '04', 'ABRIL': '04',
    'MAY': '05', 'MAI': '05', 'MAIO': '05',
    'JUN': '06', 'JUNHO': '06',
    'JUL': '07', 'JULHO': '07',
    'AUG': '08', 'AGO': '08', 'AGOSTO': '08',
    'SEP': '09', 'SET': '09', 'SETEMBRO': '09',
    'OCT': '10', 'OUT': '10', 'OUTUBRO': '10',
    'NOV': '11', 'NOVEMBRO': '11',
    'DEC': '12', 'DEZ': '12', 'DEZEMBRO': '12'
}

print(f"📂 Vasculhando a pasta: {PASTA_DADOS}")
arquivos_excel = sorted(
    glob.glob(os.path.join(PASTA_DADOS, "*.xls")) +
    glob.glob(os.path.join(PASTA_DADOS, "*.xlsx")) +
    glob.glob(os.path.join(PASTA_DADOS, "*.xlsm"))
)

if not arquivos_excel:
    print("❌ Nenhum arquivo Excel encontrado na pasta 'dados_frota'.")
else:
    print(f"📊 Iniciando processamento dinâmico de {len(arquivos_excel)} arquivos (Histórico 2015-2025)...\n")
    dados_totais = []
    for caminho_arquivo in arquivos_excel:
        nome_arquivo = os.path.basename(caminho_arquivo)
        
        try:
            # 1. Identificação precisa do Período pelo Nome do Arquivo
            nome_limpo = nome_arquivo.upper().replace(" ", "").replace("-", "").replace("_", "")
            busca = re.search(r'(JAN(?:EIRO)?|FEV(?:EREIRO)?|MAR(?:CO)?|ABR(?:IL)?|MAI(?:O)?|JUN(?:HO)?|JUL(?:HO)?|AGO(?:STO)?|SET(?:EMBRO)?|OUT(?:UBRO)?|NOV(?:EMBRO)?|DEZ(?:EMBRO)?).*?([0-9]{2,4})', nome_limpo)
            
            if busca:
                ano = busca.group(2)
                ano = f"20{ano}" if len(ano) == 2 else ano
                periodo_chave = f"{ano}-{MESES_MAPA[busca.group(1)]}"
            else:
                print(f"⚠️ Nome de arquivo fora do padrão de data: {nome_arquivo}")
                continue

            # 2. Varredura adaptativa de Layouts internos (Abas e Linhas de Cabeçalho)
            engine = escolher_engine(caminho_arquivo)
            excel_file = pd.ExcelFile(caminho_arquivo, engine=engine)
            sucesso_no_arquivo = False

            for nome_aba in excel_file.sheet_names:
                # Testa diferentes offsets de linhas por causa dos cabeçalhos institucionais mutáveis do Governo
                for linhas_para_pular in [0, 1, 2, 3, 4]:
                    df = pd.read_excel(caminho_arquivo, sheet_name=nome_aba, skiprows=linhas_para_pular, engine=engine)
                    
                    if df.empty or len(df.columns) < 2:
                        continue
                    
                    # Normalização agressiva dos nomes das colunas
                    df.columns = df.columns.astype(str).str.strip().str.replace('\n', ' ').str.upper()
                    
                    # Localiza a coluna geográfica (UF / Região) - Geralmente é a primeira
                    coluna_uf = df.columns[0]
                    
                    # Busca inteligente de colunas por aproximação (evita erros de cortes como 'MOTOCICLET')
                    colunas_moto = [c for c in df.columns if 'MOTOCICL' in c]
                    colunas_motoneta = [c for c in df.columns if 'MOTONET' in c]
                    
                    if colunas_moto or colunas_motoneta:
                        # Filtra a linha de São Paulo tratando espaços extras e acentos
                        df_sp = df[df[coluna_uf].apply(normalize_text) == "SAO PAULO"]
                        
                        if not df_sp.empty:
                            qtd_moto = 0
                            if colunas_moto:
                                col_m = colunas_moto[0]
                                val_m = df_sp[col_m].values[0]
                                qtd_moto = int(float(str(val_m).replace('.', '').replace(',', '').strip())) if pd.notna(val_m) and str(val_m).strip() != '' else 0
                            
                            # Puxa a motoneta se ela estiver presente nesta tabela
                            qtd_motoneta = 0
                            if colunas_motoneta:
                                col_mn = colunas_motoneta[0]
                                val_mn = df_sp[col_mn].values[0]
                                if pd.notna(val_mn) and str(val_mn).strip() != '':
                                    qtd_motoneta = int(float(str(val_mn).replace('.', '').replace(',', '').strip()))
                            
                            qtd_total = qtd_moto + qtd_motoneta
                            
                            if qtd_total > 0:
                                dados_totais.append({
                                    "Periodo": periodo_chave,
                                    "Estado": "São Paulo",
                                    "Quantidade_Motocicletas": qtd_total
                                })
                                print(f"✅ {periodo_chave} extraído da aba [{nome_aba}] -> Total: {qtd_total:,} (Moto: {qtd_moto:,} | Motoneta: {qtd_motoneta:,})")
                                sucesso_no_arquivo = True
                                break
                if sucesso_no_arquivo:
                    break

            if not sucesso_no_arquivo:
                print(f"❌ Não foi possível alinhar a estrutura interna do arquivo: {nome_arquivo}")

        except Exception as e:
            print(f"❌ Erro crítico no arquivo {nome_arquivo}: {e}")

    # 3. Compilação e Ordenação Cronológica Estrita
    if dados_totais:
        df_consolidado = pd.DataFrame(dados_totais)
        
        # Elimina possíveis leituras duplicadas do mesmo período e ordena mês a mês
        df_consolidado = df_consolidado.drop_duplicates(subset=["Periodo"])
        df_consolidado = df_consolidado.sort_values(by="Periodo").reset_index(drop=True)
        
        caminho_saida_csv = os.path.join(DIRETORIO_DO_SCRIPT, "frota_motocicletas_sp_historico_consolidado.csv")
        caminho_saida_xlsx = os.path.join(DIRETORIO_DO_SCRIPT, "frota_motocicletas_sp_historico_consolidado.xlsx")
        df_consolidado.to_csv(caminho_saida_csv, index=False, encoding="utf-8-sig")
        df_consolidado.to_excel(caminho_saida_xlsx, index=False)
        
        print("\n" + "="*70)
        print("🎉 PROCESSAMENTO COMPLETO REALIZADO!")
        print(f"💾 Arquivo unificado gerado: {caminho_saida_csv}")
        print(f"💾 Arquivo unificado gerado: {caminho_saida_xlsx}")
        print(f"📈 Total de meses indexados com sucesso: {len(df_consolidado)}")
        print("="*70)
    else:
        print("\n❌ Falha geral: Nenhum dado passou pelos critérios de validação.")
    
