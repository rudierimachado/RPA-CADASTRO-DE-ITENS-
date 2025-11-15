		


# arquivo: tarefa4.py

import time
import logging
import pyautogui
import win32com.client
import os
import subprocess
import numpy as np
import cv2

def find_image_cv2(template_path, confidence=0.7):
    """
    Localiza uma imagem na tela usando OpenCV para maior precisão.
    """
    try:
        # Captura a tela
        screenshot = pyautogui.screenshot()
        screenshot = np.array(screenshot)
        screenshot_gray = cv2.cvtColor(screenshot, cv2.COLOR_BGR2GRAY)
        
        # Carrega o template
        template = cv2.imread(template_path, 0)
        if template is None:
            logging.error(f"Não foi possível carregar a imagem: {template_path}")
            return None
            
        # Realiza a correspondência de template
        result = cv2.matchTemplate(screenshot_gray, template, cv2.TM_CCOEFF_NORMED)
        min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)
        
        if max_val >= confidence:
            # Calcula as coordenadas do centro da imagem
            h, w = template.shape
            center_x = max_loc[0] + w // 2
            center_y = max_loc[1] + h // 2
            logging.info(f"Imagem '{template_path}' encontrada com confiança {max_val:.2f}")
            return (center_x, center_y)
        else:
            logging.warning(f"Imagem '{template_path}' não encontrada (confiança: {max_val:.2f})")
            return None
            
    except Exception as e:
        logging.error(f"Erro ao procurar imagem com OpenCV: {e}")
        return None

def formatar_valor(valor):
    """
    Formata o valor removendo o '.0' no final se for um número inteiro.
    """
    if valor is None:
        return ""
    if isinstance(valor, (int, float)):
        # Converte para inteiro se for um número sem parte decimal
        if valor == int(valor):
            return str(int(valor))
    return str(valor)

def fechar_todas_instancias_excel():
    """
    Fecha todas as instâncias do Excel que estejam abertas.
    """
    try:
        # Tenta fechar Excel usando COM
        try:
            excel = win32com.client.GetObject('Excel.Application')
            excel.Quit()
        except:
            pass
        
        # Força fechamento via taskkill
        subprocess.run('taskkill /f /im excel.exe', shell=True, stderr=subprocess.PIPE)
        logging.info("Todas as instâncias do Excel foram fechadas")
        time.sleep(2)  # Aguarda para garantir que o Excel foi fechado
    except Exception as e:
        logging.warning(f"Aviso ao tentar fechar Excel: {e}")

def executar_tarefa4(excel_path, linha):
    """
    Processa as colunas 6 e 7 da planilha e realiza operações de navegação.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        linha (int): Número da linha a ser processada
        
    Returns:
        bool: True se a tarefa for concluída com sucesso, False caso contrário
    """
    try:
        # Fechar todas as instâncias do Excel
        fechar_todas_instancias_excel()
        
        # Abrir o Excel para ler os valores das colunas 6 e 7
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Valores a serem lidos
        valor_coluna_6 = None
        valor_coluna_7 = None
        
        try:
            # Abrir a planilha
            workbook = excel.Workbooks.Open(os.path.abspath(excel_path))
            sheet = workbook.Worksheets("SYSTEAM")
            
            # Ler valores
            valor_coluna_6 = sheet.Cells(linha, 6).Value
            valor_coluna_7 = sheet.Cells(linha, 7).Value
            
            # Fechar sem salvar, pois só estamos lendo
            workbook.Close(SaveChanges=False)
            excel.Quit()
            
            logging.info(f"Valores lidos: Coluna 6 = {valor_coluna_6}, Coluna 7 = {valor_coluna_7}")
        except Exception as e:
            logging.error(f"Erro ao ler valores: {e}")
            try:
                workbook.Close(SaveChanges=False)
                excel.Quit()
            except:
                pass
            return False
        
        # Aguardar um pouco antes de continuar
        time.sleep(1)
        
        # Processar coluna 6
        valor_formatado_6 = formatar_valor(valor_coluna_6)
        pyautogui.write(valor_formatado_6, interval=0.1)
        logging.info(f"Valor da coluna 6 digitado: {valor_formatado_6}")
        pyautogui.press("tab")
        time.sleep(0.5)
        
        # Processar coluna 7
        valor_formatado_7 = formatar_valor(valor_coluna_7)
        pyautogui.write(valor_formatado_7, interval=0.1)
        logging.info(f"Valor da coluna 7 digitado: {valor_formatado_7}")
        pyautogui.press("tab")
        time.sleep(0.5)
        
        # Navegação adicional
        logging.info("Pressionando DOWN")
        pyautogui.press("down")
        time.sleep(2)
        
        logging.info("Pressionando UP")
        pyautogui.press("up")
        time.sleep(2)
        
        logging.info("Cliente atualizado com sucesso")
        
        # Clicar na aba unidade.PNG
        logging.info("Procurando aba 'unidade.PNG'...")
        unidade_pos = find_image_cv2("img\\unidade.PNG", confidence=0.7)
        if unidade_pos:
            pyautogui.click(unidade_pos)
            logging.info("Aba 'unidade.PNG' clicada com sucesso")
        else:
            logging.error("Não foi possível localizar a aba 'unidade.PNG'")
            return False
        
        logging.info("Tarefa 4 concluída com sucesso")
        return True
        
    except Exception as e:
        logging.error(f"Erro na tarefa 4: {e}")
        return False
		