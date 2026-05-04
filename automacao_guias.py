import os
import re
import shutil
import sys
import pandas as pd
from pypdf import PdfReader

# Lógica para definir a pasta de trabalho de forma robusta
if getattr(sys, 'frozen', False):
    # Se estiver rodando como executável (.exe)
    PASTA_GERAL = os.path.dirname(sys.executable)
else:
    # Se estiver rodando como script Python (.py)
    PASTA_GERAL = os.path.dirname(os.path.abspath(__file__))
    
def extrair_dados_do_pdf(caminho_arquivo):
    """
    Função para ler o PDF e extrair os dados de forma robusta.
    """
    try:
        leitor = PdfReader(caminho_arquivo)
        texto_completo = ""
        for pagina in leitor.pages:
            texto_completo += pagina.extract_text() + "\n"

        dados = {
            "Data": "Não encontrada",
            "Número da Guia": "Não encontrada",
            "Nome": "Não encontrado",
            "Número da Identidade": "Não encontrada",
            "Faixa Etária": "Não encontrada",
            "Grupo": "Não encontrado",
            "Procedimento": "Não encontrado",
            "Cod DGP": "Não encontrada",
            "Sessões": "Não encontrada"
        }

        # 1. Data
        data_match = re.search(r"Data:\s*(\d{2}/\d{2}/\d{4})", texto_completo)
        if data_match:
            dados["Data"] = data_match.group(1)

        # 2. Número da Guia
        guia_match = re.search(r"GUIA DE ENCAMINHAMENTO.*?Nr:\s*(\d+)", texto_completo, re.IGNORECASE | re.DOTALL)
        if guia_match:
            dados["Número da Guia"] = guia_match.group(1)

        # 3. Extração do Nome com limpeza de dados adicionais da tabela
        titular_match = re.search(r"Titular:\s*\(PACIENTE\)", texto_completo, re.IGNORECASE)
        if titular_match:
            start_idx = titular_match.end()
            rest_text = texto_completo[start_idx:]
            linhas = rest_text.split('\n')
            for linha in linhas:
                linha_limpa = linha.strip()
                if linha_limpa:
                    for termo_indesejado in ["UG Origem", "Prec CP", "Assinatura do Responsável"]:
                        if termo_indesejado in linha_limpa:
                            linha_limpa = linha_limpa.split(termo_indesejado)[0].strip()
                    dados["Nome"] = linha_limpa.replace('"', '').strip()
                    break

        # 4. Número da Identidade
        clean_text = texto_completo.replace('\n', ' ').replace('\r', ' ')
        prec_match = re.search(r"Prec\s*CP:?\s*([A-Za-z0-9\-\.]+)", clean_text, re.IGNORECASE)
        if prec_match:
            dados["Número da Identidade"] = prec_match.group(1).strip()

        # 5. Faixa Etária
        faixa_match = re.search(r"Faixa:\s*([0-9]{1,2}\s*a\s*[0-9]{1,2})", texto_completo, re.IGNORECASE)
        if faixa_match:
            dados["Faixa Etária"] = faixa_match.group(1).strip()

        # 6. Grupo
        grupo_match = re.search(r"Grupo:\s*(.*?)(?=\s*Faixa:)", texto_completo, re.IGNORECASE | re.DOTALL)
        if grupo_match:
            dados["Grupo"] = grupo_match.group(1).strip()

        # 7. Procedimento, Cod DGP e Sessões
        proc_start = texto_completo.find("Procedimentos:")
        if proc_start != -1:
            sub_text = texto_completo[proc_start:]
            cod_match = re.search(r"\b\d{8}\b", sub_text)
            
            if cod_match:
                cod_dgp = cod_match.group(0)
                dados["Cod DGP"] = cod_dgp
                idx_code = sub_text.find(cod_dgp)
                
                pre_code_text = sub_text[:idx_code].replace("Procedimentos:", "").strip()
                for cabecalho in ["Cod DGP:", "Quant", "V.Unit", "Pos-Aud:"]:
                    pre_code_text = pre_code_text.replace(cabecalho, "")
                
                dados["Procedimento"] = " ".join(pre_code_text.split()).replace('"', '').strip()

                post_code_text = sub_text[idx_code + len(cod_dgp):].strip()
                match_quant = re.search(r'\b(\d{1,3})\b', post_code_text)
                if match_quant:
                    dados["Sessões"] = match_quant.group(1)

        return dados

    except Exception as e:
        print(f"Erro ao ler o arquivo: {e}")
        return None

def limpar_nome_arquivo(nome):
    """
    Remove caracteres inválidos para nomes de arquivos no Windows/Linux.
    """
    return re.sub(r'[\\/*?:"<>|]', "", nome)

def main():
    lista_de_dados = []
    
    if not os.path.exists(PASTA_GERAL):
        print(f"A pasta {PASTA_GERAL} não foi encontrada. Verifique o caminho.")
        return
        
    print("Iniciando o processamento de todos os arquivos PDF...\n")
    
    arquivos_encontrados = False
    for arquivo in os.listdir(PASTA_GERAL):
        if arquivo.lower().endswith('.pdf'):
            arquivos_encontrados = True
            caminho_arquivo = os.path.join(PASTA_GERAL, arquivo)
            dados = extrair_dados_do_pdf(caminho_arquivo)
            
            if dados and dados["Nome"] != "Não encontrado" and dados["Data"] != "Não encontrada":
                nome_limpo = limpar_nome_arquivo(dados["Nome"])
                data_formatada = dados["Data"].replace("/", "-")
                novo_nome = f"{nome_limpo} - {data_formatada}.pdf"
                
                mes_ano = dados["Data"][3:].replace("/", "-")
                pasta_mes = os.path.join(PASTA_GERAL, mes_ano)
                
                if not os.path.exists(pasta_mes):
                    os.makedirs(pasta_mes)
                    
                caminho_novo_arquivo = os.path.join(pasta_mes, novo_nome)
                
                if not os.path.exists(caminho_novo_arquivo):
                    shutil.move(caminho_arquivo, caminho_novo_arquivo)
                else:
                    if os.path.exists(caminho_arquivo):
                        os.remove(caminho_arquivo)
                        
                lista_de_dados.append(dados)
                print(f"Processado: {novo_nome}")
                
    if not arquivos_encontrados:
        print("Nenhum arquivo PDF encontrado na pasta para processamento.")
        return

    caminho_arquivo_saida = os.path.join(PASTA_GERAL, "base_de_dados.xlsx")
    
    if os.path.exists(caminho_arquivo_saida):
        try:
            df_existente = pd.read_excel(caminho_arquivo_saida)
            if 'Unnamed: 0' in df_existente.columns:
                df_existente = df_existente.drop(columns=['Unnamed: 0'])
                
            df_novo = pd.DataFrame(lista_de_dados)
            df_final = pd.concat([df_existente, df_novo], ignore_index=True)
        except Exception as e:
            print(f"Erro ao ler base anterior, criando nova base: {e}")
            df_final = pd.DataFrame(lista_de_dados)
    else:
        df_final = pd.DataFrame(lista_de_dados)
        
    if not df_final.empty:
        df_final['Número da Guia'] = df_final['Número da Guia'].astype(str)
        df_final = df_final.drop_duplicates(subset=["Número da Guia"], keep="last")
        
        df_final['Data'] = pd.to_datetime(df_final['Data'], format='%d/%m/%Y')
        df_final = df_final.sort_values(by="Data")
        df_final['Data'] = df_final['Data'].dt.strftime('%d/%m/%Y')
        
        df_final.to_excel(caminho_arquivo_saida, index=False)
        print(f"\nSucesso! Arquivos processados, base de dados salva em '{caminho_arquivo_saida}'.")
    else:
        print("\nNenhum dado foi extraído ou não existem novos arquivos para processar.")

if __name__ == "__main__":
    main()