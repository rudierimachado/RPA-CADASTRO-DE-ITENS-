

# arquivo: tarefa1.py

import ctypes
import logging
import pyautogui
import time
import subprocess
import pygetwindow as gw
import os
from dotenv import load_dotenv

# Carregar variáveis de ambiente
load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

def disable_capslock():
    """
    Desativa o Caps Lock caso esteja ativo.
    """
    VK_CAPITAL = 0x14
    # se o bit menos significativo estiver setado, CapsLock está ativo
    if ctypes.windll.user32.GetKeyState(VK_CAPITAL) & 0x0001:
        logging.info("Caps Lock ativo. Desativando...")
        pyautogui.press("capslock")
        logging.info("Caps Lock desativado.")
    else:
        logging.info("Caps Lock já desativado.")

def abrir_programa():
    """
    Abre o Distri.exe e aguarda sua inicialização.

    Returns:
        bool: True se a janela do programa for aberta, False caso contrário.
    """
    try:
        exe_path = os.getenv('DISTRI_EXE_PATH')
        logging.info(f"Abrindo o programa {exe_path}")
        subprocess.Popen(exe_path)
        timeout = 30
        start_time = time.time()
        while time.time() - start_time < timeout:
            if gw.getWindowsWithTitle("Distri"):
                logging.info("Janela do programa 'Distri' encontrada.")
                return True
            time.sleep(5)
        logging.error("Timeout ao aguardar a janela do programa 'Distri'.")
        return False
    except Exception as e:
        logging.error(f"Erro ao abrir o programa: {e}")
        return False

def realizar_login(empresa):
    """
    Digita usuário, senha e número da empresa na tela de login do Distri.

    Args:
        empresa (str): código da empresa a ser digitado

    Returns:
        bool: True se o login for efetuado (tecla Enter disparada), False caso contrário.
    """
    try:
        # usuário
        pyautogui.write(os.getenv('ROBO_USERNAME'), interval=0.2)
        time.sleep(1)
        pyautogui.press("tab")
        time.sleep(1)
        logging.info("Usuário digitado.")

        # senha (sem CapsLock)
        disable_capslock()
        pyautogui.write(os.getenv('ROBO_PASSWORD'), interval=0.1)
        pyautogui.press("tab")
        time.sleep(1)

        # empresa (recebida como parâmetro)
        pyautogui.write(str(empresa), interval=0.1)
        pyautogui.press("tab")
        logging.info(f"Empresa '{empresa}' digitada.")

        # confirmar
        pyautogui.press("enter")
        logging.info("Login confirmado.")
        return True

    except Exception as e:
        logging.error(f"Erro durante o login: {e}")
        return False

