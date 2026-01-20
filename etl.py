import datetime
import os
import time
import random
import psycopg2
import requests as rq
import pandas as pd
from tqdm import tqdm
from conexao import conexao

# === CONFIGURAÇÕES ===
ano_atual = datetime.datetime.now().year
mes_atual = datetime.datetime.now().month
caminho_pasta = "downloads_redesim"
os.makedirs(caminho_pasta, exist_ok=True)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/118.0.0.0 Safari/537.36",
    "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}

# === FUNÇÃO DE DOWNLOAD COM BACKOFF ===
def baixar_arquivo(ano, mes, tentativas=5):
    nome_arquivo = f"solicitacoes_{ano}_{mes}.xlsx"
    caminho_arquivo = os.path.join(caminho_pasta, nome_arquivo)
    url = f"https://estatistica.redesim.gov.br/tempos-abertura-redesim/exportar/solicitacoes?mes={mes}&ano={ano}"

    for tentativa in range(1, tentativas + 1):
        try:
            response = rq.get(url, headers=HEADERS, timeout=60)
            if response.status_code == 200 and len(response.content) > 10000:
                with open(caminho_arquivo, "wb") as f:
                    f.write(response.content)
                return caminho_arquivo
            elif response.status_code == 400:
                pass
            else:
                print(f"❌ {nome_arquivo} falhou (status {response.status_code})")
        except Exception as e:
            print(f"⚠️ Erro em {nome_arquivo}: {e}")
        espera = random.uniform(2, 5) * tentativa
        print(f"⏳ Repetindo {nome_arquivo} em {espera:.1f}s...")
        time.sleep(espera)

    print(f"🚫 Falha definitiva ao baixar {nome_arquivo}")
    return None


def ler_e_limpar_arquivo(caminho_arquivo):
    try:
        df = pd.read_excel(caminho_arquivo)
        df.columns = df.iloc[0]
        df = df.drop(index=0).reset_index(drop=True)
        df = df[df['UF'] == 'MT'].reset_index(drop=True)
        if 'DATA DEFERIMENTO' in df.columns:
            df['DATA DEFERIMENTO'] = pd.to_datetime(df['DATA DEFERIMENTO'], format='%d/%m/%Y').dt.date
        os.remove(caminho_arquivo)
        return df
    except Exception as e:
        print(f"⚠️ Erro ao ler {caminho_arquivo}: {e}")
        return None


def executar_sql(df):
    cur = conexao.cursor()
    cur.execute('SET search_path TO redesim, public')


    cur.execute('''
    CREATE TABLE IF NOT EXISTS redesim.dados_abertura_empresas (
        serial_estado TEXT,
        horas_viabilidade_total NUMERIC,
        horas_registro_total NUMERIC,
        tempo_abertura NUMERIC,
        estado TEXT,
        municipio TEXT,
        data_deferimento DATE
    );
    ''')

    cur.execute('TRUNCATE TABLE redesim.dados_abertura_empresas;')

    registros = []
    for _, i in df.iterrows():
        try:
            registros.append((
                i['SERIAL'],
                i['QTDE.  HH VIABILIDADE TOTAL'],
                i['QTDE. HORAS DEFERIMENTO'],
                i['Tempo de abertura'],
                i['UF'],
                i['MUNICÍPIO'],
                i['DATA DEFERIMENTO']
            ))
        except Exception as e:
            print(f"⚠️ Linha ignorada (erro ao preparar): {e}")


    inserir = '''
        INSERT INTO redesim.dados_abertura_empresas 
        (serial_estado, horas_viabilidade_total, horas_registro_total, tempo_abertura, estado, municipio, data_deferimento)
        VALUES (%s, %s, %s, %s, %s, %s, %s)
    '''

    try:
        cur.executemany(inserir, registros)
        conexao.commit()
        print(f"✅ {len(registros)} registros inseridos com sucesso!")
    except Exception as e:
        conexao.rollback()
        print(f"Erro ao inserir em lote: {e}")

    cur.close()

# === PIPELINE PRINCIPAL ===
if __name__ == "__main__":
    print("Iniciando downloads com controle de taxa (1 por vez)...")

    arquivos_baixados = []
    for ano in range(2024, ano_atual + 1):
        for mes in tqdm(range(1, 13), desc=f"Baixando {ano}", ncols=80):
            arquivo = baixar_arquivo(ano, mes)
            if arquivo:
                arquivos_baixados.append(arquivo)
            time.sleep(random.uniform(1.5, 3.5))

    print(f"{len(arquivos_baixados)} arquivos baixados com sucesso!")

    if not arquivos_baixados:
        print("Nenhum arquivo foi baixado. Encerrando...")
        exit()

    print("🧹 Lendo e limpando arquivos...")
    lista_dados = []
    for arquivo in tqdm(arquivos_baixados, desc="Processando", ncols=80):
        df = ler_e_limpar_arquivo(arquivo)
        if df is not None:
            lista_dados.append(df)

    print(f" {len(lista_dados)} planilhas processadas.")

    if not lista_dados:
        print("Nenhum dado foi carregado. Encerrando...")
        exit()

    df_completo = pd.concat(lista_dados, ignore_index=True)


    df_completo["Tempo de abertura"] = (
        df_completo["QTDE.  HH VIABILIDADE TOTAL"].astype(float)
        + df_completo["QTDE. HORAS DEFERIMENTO"].astype(float)
    )

    colunas_desejadas = [
        "SERIAL",
        "QTDE.  HH VIABILIDADE TOTAL",
        "QTDE. HORAS DEFERIMENTO",
        "Tempo de abertura",
        "MUNICÍPIO",
        "UF",
        "DATA DEFERIMENTO",
    ]
    df_completo = df_completo[colunas_desejadas]

    df_completo.to_excel("dados_processados.xlsx", index=False)
    print("💾 Arquivo 'dados_processados.xlsx' salvo com sucesso!")

    print("📤 Inserindo dados no banco de dados...")
    executar_sql(df_completo)
    print("🏁 Processo concluído com sucesso!")
