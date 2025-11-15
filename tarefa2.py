
#tarefa2.py
import time
import logging
import pyautogui

def acessar_modulo_itens(pedido):
    """
    Acessa o módulo de itens no sistema e digita o próximo pedido.

    Args:
        pedido (str): código do pedido a ser digitado.

    Returns:
        bool: True se acessou e digitou com sucesso, False caso contrário
    """
    try:
        # Aguarda carregamento da tela após login
        time.sleep(5)

        # Clicar na imagem "systeam.PNG"
        location_systeam = pyautogui.locateCenterOnScreen("img\\systeam.PNG", confidence=0.8)
        if not location_systeam:
            logging.error("Imagem 'systeam.PNG' não encontrada na tela.")
            return False
        pyautogui.click(location_systeam)
        logging.info("Imagem 'systeam.PNG' clicada com sucesso.")
        time.sleep(2)

        # Digitar "item"
        pyautogui.write("item", interval=0.1)
        logging.info("Texto 'item' digitado com sucesso.")

        # Espera breve antes de interagir com o próximo campo
        time.sleep(1)

        # Clicar no campo representado pela imagem "item2.PNG"
        location_item2 = pyautogui.locateCenterOnScreen("img\\item2.PNG", confidence=0.8)
        if not location_item2:
            logging.error("Imagem 'item2.PNG' não encontrada na tela.")
            return False
        pyautogui.click(location_item2)
        logging.info("Imagem 'item2.PNG' clicada com sucesso.")
        time.sleep(5)

        # Digitar o pedido extraído previamente
        pyautogui.write(str(pedido), interval=0.1)
        logging.info(f"Pedido '{pedido}' digitado com sucesso.")
        time.sleep(1)
        pyautogui.press("f11")
        time.sleep(3)
        return True
    
        

    except Exception as e:
        logging.error(f"Erro ao acessar módulo de itens: {e}")
        return False


