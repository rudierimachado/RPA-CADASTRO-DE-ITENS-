# arquivo: tarefa5.py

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
    Localiza uma imagem na tela usando OpenCV para maior precisÃ£o.
    """
    try:
        # Captura a tela
        screenshot = pyautogui.screenshot()
        screenshot = np.array(screenshot)
        screenshot_gray = cv2.cvtColor(screenshot, cv2.COLOR_BGR2GRAY)
        
        # Carrega o template
        template = cv2.imread(template_path, 0)
        if template is None:
            logging.error(f"NÃ£o foi possÃ­vel carregar a imagem: {template_path}")
            return None
            
        # Realiza a correspondÃªncia de template
        result = cv2.matchTemplate(screenshot_gray, template, cv2.TM_CCOEFF_NORMED)
        min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)
        
        if max_val >= confidence:
            # Calcula as coordenadas do centro da imagem
            h, w = template.shape
            center_x = max_loc[0] + w // 2
            center_y = max_loc[1] + h // 2
            logging.info(f"Imagem '{template_path}' encontrada com confianÃ§a {max_val:.2f}")
            return (center_x, center_y)
        else:
            logging.warning(f"Imagem '{template_path}' nÃ£o encontrada (confianÃ§a: {max_val:.2f})")
            return None
            
    except Exception as e:
        logging.error(f"Erro ao procurar imagem com OpenCV: {e}")
        return None

def formatar_valor(valor):
    """
    Formata o valor removendo o '.0' no final se for um nÃºmero inteiro.
    Se for decimal, substitui o ponto por vÃ­rgula.
    """
    if valor is None:
        return ""
        
    if isinstance(valor, (int, float)):
        # Converte para inteiro se for um nÃºmero sem parte decimal
        if valor == int(valor):
            return str(int(valor))
        else:
            # Substitui ponto por vÃ­rgula para nÃºmeros decimais
            return str(valor).replace('.', ',')
    
    # Se for string, tambÃ©m substitui pontos por vÃ­rgulas
    if isinstance(valor, str) and '.' in valor:
        return valor.replace('.', ',')
        
    return str(valor)

def fechar_todas_instancias_excel():
    """
    Fecha todas as instÃ¢ncias do Excel que estejam abertas.
    """
    try:
        # Tenta fechar Excel usando COM
        try:
            excel = win32com.client.GetObject('Excel.Application')
            excel.Quit()
        except:
            pass
        
        # ForÃ§a fechamento via taskkill
        subprocess.run('taskkill /f /im excel.exe', shell=True, stderr=subprocess.PIPE)
        logging.info("Todas as instÃ¢ncias do Excel foram fechadas")
        time.sleep(2)  # Aguarda para garantir que o Excel foi fechado
    except Exception as e:
        logging.warning(f"Aviso ao tentar fechar Excel: {e}")

def processar_campos_bruto(excel_path, linha):
    """
    Processa os campos de medidas brutas.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        linha (int): NÃºmero da linha a ser processada
        
    Returns:
        bool: True se os campos foram processados com sucesso, False caso contrÃ¡rio
    """
    logging.info("===== PROCESSANDO CAMPOS BRUTO =====")
    logging.info(f"Processando a linha {linha}")
    
    try:
        # Fechar todas as instÃ¢ncias do Excel
        fechar_todas_instancias_excel()
        
        # Abrir o Excel para ler os valores das colunas 8 e 9
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Valores a serem lidos
        pa_valor = None
        col8_valor = None
        col9_valor = None
        
        try:
            # Abrir a planilha
            workbook = excel.Workbooks.Open(os.path.abspath(excel_path))
            sheet = workbook.Worksheets("SYSTEAM")
            
            # Ler valores
            pa_valor = sheet.Cells(linha, 2).Value
            col8_valor = sheet.Cells(linha, 8).Value
            col9_valor = sheet.Cells(linha, 9).Value
            
            # Fechar sem salvar, pois sÃ³ estamos lendo
            workbook.Close(SaveChanges=False)
            excel.Quit()
            
            logging.info(f"Valores na linha {linha}:")
            logging.info(f"  - PA (Col 2): {pa_valor}")
            logging.info(f"  - Campo 8 (Col 8): {col8_valor} (tipo: {type(col8_valor).__name__})")
            logging.info(f"  - Campo 9 (Col 9): {col9_valor} (tipo: {type(col9_valor).__name__})")
        except Exception as e:
            logging.error(f"Erro ao ler valores: {e}")
            try:
                workbook.Close(SaveChanges=False)
                excel.Quit()
            except:
                pass
            return False
        
        # Formata os valores para entrada
        valor_formatado_8 = formatar_valor(col8_valor)
        valor_formatado_9 = formatar_valor(col9_valor)
        logging.info(f"Formatados: Campo 8: {col8_valor} â†’ {valor_formatado_8}; Campo 9: {col9_valor} â†’ {valor_formatado_9}")
        
        # Localiza imagem 'bruto.PNG'
        pos = find_image_cv2("img\\bruto.PNG", confidence=0.7)
        
        if pos:
            logging.info(f"Imagem 'bruto.PNG' encontrada na posiÃ§Ã£o {pos}")
            time.sleep(1)
            
            # Calcula posiÃ§Ã£o de clique (90 pixels Ã  direita)
            target_x = pos[0] + 90
            target_y = pos[1]
            logging.info(f"Clicando na posiÃ§Ã£o ({target_x}, {target_y})")
            pyautogui.doubleClick(target_x, target_y)
            
            # Limpa o campo antes de inserir o valor
            logging.info("Limpando o campo (Ctrl+A, Delete)")
            pyautogui.hotkey('ctrl', 'a')
            time.sleep(0.2)
            pyautogui.press('delete')
            time.sleep(0.2)
            
            # Digita valores
            logging.info(f"Digitando valor do campo 8: {valor_formatado_8}")
            pyautogui.write(valor_formatado_8, interval=0.1)
            logging.info("Pressionando TAB")
            pyautogui.press('tab')
            time.sleep(0.5)
            
            logging.info(f"Digitando valor do campo 9: {valor_formatado_9}")
            pyautogui.write(valor_formatado_9, interval=0.1)
            logging.info("Pressionando F6 para finalizar")
            pyautogui.press('f6')
            time.sleep(2)
            
            logging.info(f"===== PROCESSAMENTO CONCLUÃDO NA LINHA {linha} =====")
            return True
        else:
            logging.error("Imagem 'bruto.PNG' nÃ£o encontrada.")
            return False
            
    except Exception as e:
        logging.error(f"Erro ao processar campos bruto: {e}")
        return False

def cadastro_kg(excel_path, linha):
    """
    Realiza o cadastro de medidas em KG.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        linha (int): NÃºmero da linha a ser processada
        
    Returns:
        bool: True se o cadastro foi realizado com sucesso, False caso contrÃ¡rio
    """
    try:
        # Fechar todas as instÃ¢ncias do Excel
        fechar_todas_instancias_excel()
        
        # Abrir o Excel para ler o valor da coluna 10
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Valor a ser lido
        valor_kg = None
        
        try:
            # Abrir a planilha
            workbook = excel.Workbooks.Open(os.path.abspath(excel_path))
            sheet = workbook.Worksheets("SYSTEAM")
            
            # Ler valor
            valor_kg = sheet.Cells(linha, 10).Value
            
            # Fechar sem salvar
            workbook.Close(SaveChanges=False)
            excel.Quit()
        except Exception as e:
            logging.error(f"Erro ao ler valor KG: {e}")
            try:
                workbook.Close(SaveChanges=False)
                excel.Quit()
            except:
                pass
            return False
        
        valor_kg_formatado = formatar_valor(valor_kg)
        
        logging.info(f"Iniciando cadastro KG na linha {linha}: valor da coluna 10: {valor_kg} â†’ formatado: {valor_kg_formatado}")
        
        pyautogui.press('f8')
        time.sleep(0.5)
        pyautogui.write("KG", interval=0.1)
        time.sleep(0.2)
        pyautogui.press('tab')
        time.sleep(0.2)
        pyautogui.write(valor_kg_formatado, interval=0.1)
        time.sleep(0.2)
        pyautogui.press('f6')
        time.sleep(1)
        
        logging.info(f"Cadastro KG concluÃ­do na linha {linha}.")
        return True
    except Exception as e:
        logging.error(f"Erro ao cadastrar KG: {e}")
        return False

def processar_unidades_medida(excel_path, linha):
    """
    Processa as unidades de medida, cadastrando cada uma a partir da coluna 11.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        linha (int): NÃºmero da linha a ser processada
        
    Returns:
        bool: True se as unidades foram processadas com sucesso, False caso contrÃ¡rio
    """
    try:
        logging.info("===== PROCESSANDO UNIDADES DE MEDIDA =====")
        
        # Fechar todas as instÃ¢ncias do Excel
        fechar_todas_instancias_excel()
        
        # Abrir o Excel para ler cabeÃ§alhos e valores
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Lista para armazenar unidades e valores
        unidades = []
        
        try:
            # Abrir a planilha
            workbook = excel.Workbooks.Open(os.path.abspath(excel_path))
            sheet = workbook.Worksheets("SYSTEAM")
            
            # Identificar unidades a partir dos cabeÃ§alhos na linha 7
            for col in range(11, 15):
                header = sheet.Cells(7, col).Value
                if header:
                    valor = sheet.Cells(linha, col).Value
                    unidades.append((col, header, valor))
            
            # Fechar sem salvar
            workbook.Close(SaveChanges=False)
            excel.Quit()
            
            logging.info(f"Foram encontradas {len(unidades)} unidades para cadastrar.")
        except Exception as e:
            logging.error(f"Erro ao ler unidades: {e}")
            try:
                workbook.Close(SaveChanges=False)
                excel.Quit()
            except:
                pass
            return False
        
        # Processa cada unidade encontrada
        for col, header, valor in unidades:
            if valor is None or str(valor).strip() == "":
                logging.info(f"Valor nulo para a unidade '{header}'. Pulando.")
                continue
                
            valor_formatado = formatar_valor(valor)
            logging.info(f"Processando unidade '{header}' com valor: {valor_formatado}")
            
            pyautogui.press('f8')
            time.sleep(0.5)
            pyautogui.write(str(header), interval=0.1)
            time.sleep(0.2)
            pyautogui.press('tab')
            time.sleep(0.2)
            pyautogui.write(valor_formatado, interval=0.1)
            time.sleep(0.2)
            pyautogui.press('f6')
            time.sleep(1)
        
        # ApÃ³s cadastrar as unidades, salva com F2 e reinicia a tela com F11
        pyautogui.press('f2')
        time.sleep(3)
        pyautogui.press('f11')
        logging.info("F2 e F11 pressionados para reiniciar a tela.")
        logging.info("Finalizando cadastro de unidades. Aguardando ...")
        time.sleep(20)
        logging.info("Unidades cadastradas com sucesso.")
        return True
        
    except Exception as e:
        logging.error(f"Erro ao processar unidades de medida: {e}")
        return False

def executar_tarefa5(excel_path, linha):
    """
    Executa todas as etapas da tarefa 5: processar campos bruto, cadastrar KG e processar unidades.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        linha (int): NÃºmero da linha a ser processada
        
    Returns:
        bool: True se todas as etapas foram concluÃ­das com sucesso, False caso contrÃ¡rio
    """
    try:
        # Etapa 1: Processar campos bruto
        if not processar_campos_bruto(excel_path, linha):
            logging.error("Falha ao processar campos bruto")
            return False
        
        # Etapa 2: Cadastrar KG
        if not cadastro_kg(excel_path, linha):
            logging.error("Falha ao cadastrar KG")
            return False
        
        # Etapa 3: Processar unidades de medida
        if not processar_unidades_medida(excel_path, linha):
            logging.error("Falha ao processar unidades de medida")
            return False
        time.sleep(3)
        
        logging.info("Tarefa 5 concluÃ­da com sucesso!")
        return True
    
    except Exception as e:
        logging.error(f"Erro ao executar tarefa 5: {e}")
        return False