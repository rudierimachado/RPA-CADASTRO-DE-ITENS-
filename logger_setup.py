import logging
import os

def configurar_log():
    log_path = r'C:\temp\Robo_systeamPA\RPP\log.txt'  # Caminho para o arquivo de log
    if not os.path.exists(os.path.dirname(log_path)):
        os.makedirs(os.path.dirname(log_path))  # Cria a pasta se não existir
    
    # Configuração básica do logger
    logging.basicConfig(
        level=logging.DEBUG,  # Define o nível de log. Pode ser DEBUG, INFO, ERROR, etc.
        format='%(asctime)s - %(levelname)s - %(message)s',  # Formato da mensagem
        handlers=[
            logging.FileHandler(log_path),  # Arquivo de log
            logging.StreamHandler()  # Exibe também no console
        ]
    )
    logging.info("Sistema de logs iniciado.")
