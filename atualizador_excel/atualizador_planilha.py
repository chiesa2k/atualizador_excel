# -*- coding: utf-8 -*-

import win32com.client
import os
import time
import logging

# Configuração do log para registrar as atividades do script
LOG_FILE = 'log_atualizador.txt'
logging.basicConfig(filename=LOG_FILE, 
                    level=logging.INFO, 
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S')

def log_e_print(mensagem):
    """Imprime a mensagem na tela e também a registra no arquivo de log."""
    print(mensagem)
    logging.info(mensagem)

def atualizar_planilha_excel(caminho_do_arquivo, tempo_de_espera=30):
    """
    Função principal que abre uma planilha do Excel, atualiza todas as conexões de dados,
    salva e fecha o arquivo.
    
    Args:
        caminho_do_arquivo (str): O caminho completo para o arquivo .xlsx.
        tempo_de_espera (int): Segundos para aguardar a atualização dos dados.
                               Ajuste conforme a complexidade da sua consulta.
    
    Returns:
        bool: True se a operação foi bem-sucedida, False caso contrário.
    """
    caminho_absoluto = os.path.abspath(caminho_do_arquivo)

    if not os.path.exists(caminho_absoluto):
        log_e_print(f"ERRO: O arquivo '{caminho_absoluto}' não foi encontrado.")
        return False

    excel = None
    try:
        log_e_print("Iniciando a aplicação Excel...")
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        log_e_print(f"Abrindo a planilha: {os.path.basename(caminho_absoluto)}")
        workbook = excel.Workbooks.Open(caminho_absoluto)

        log_e_print("Iniciando a atualização de todas as conexões de dados...")
        workbook.RefreshAll()

        log_e_print(f"Aguardando {tempo_de_espera} segundos para a conclusão da atualização...")
        time.sleep(tempo_de_espera)

        log_e_print("Salvando a planilha...")
        workbook.Save()
        workbook.Close()

        log_e_print("SUCESSO: Planilha atualizada e salva com êxito!")
        return True

    except Exception as e:
        log_e_print(f"ERRO CRÍTICO: Ocorreu uma exceção durante a automação: {e}")
        return False

    finally:
        if excel:
            excel.Quit()
            log_e_print("Aplicação Excel fechada.")

# --- Bloco de Execução Principal ---
# Este bloco só será executado se você rodar este arquivo diretamente.
# Se outro script (como o 'executar_tudo.py') importar este arquivo,
# este trecho de código NÃO será executado.
if __name__ == "__main__":
    log_e_print("--- Iniciando teste do atualizador de planilha ---")
    
    # Coloque o caminho da sua planilha aqui para testar o script isoladamente
    caminho_da_planilha_teste = r"C:\Users\andrey.chiesa\OneDrive - SUPPLY MARINE SERVICOS LTDA\Área de Trabalho\analista_dados\SM_Gerenciamento_19_20 (6).xlsx"
    
    sucesso = atualizar_planilha_excel(caminho_da_planilha_teste)

    if sucesso:
        log_e_print("--- Teste concluído com sucesso ---")
    else:
        log_e_print("--- Teste concluído com falha. Verifique o log. ---")