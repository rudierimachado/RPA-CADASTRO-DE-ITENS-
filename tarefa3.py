import time
import logging
import pyautogui
import numpy as np
import cv2
import pyperclip
import os
import win32com.client
import subprocess
import openpyxl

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


def fechar_todas_instancias_excel():
    """
    Fecha todas as instâncias do Excel que estejam abertas.
    """
    try:
        # Tenta fechar Excel usando COM
        try:
            # Usar GetActiveObject em vez de GetObject para verificar se há instâncias ativas
            try:
                excel = win32com.client.GetActiveObject('Excel.Application')
                excel.DisplayAlerts = False
                excel.Quit()
            except:
                pass
                
            # Tentar abordagem alternativa
            try:
                import win32process
                import win32gui
                import win32api
                
                def callback(hwnd, pid_list):
                    # Verificar se é uma janela do Excel
                    if "Excel" in win32gui.GetWindowText(hwnd) and win32gui.IsWindowVisible(hwnd):
                        # Obter o PID do processo
                        _, pid = win32process.GetWindowThreadProcessId(hwnd)
                        pid_list.append(pid)
                    return True
                    
                pid_list = []
                win32gui.EnumWindows(callback, pid_list)
                for pid in pid_list:
                    try:
                        handle = win32api.OpenProcess(1, False, pid)
                        win32api.TerminateProcess(handle, -1)
                        win32api.CloseHandle(handle)
                    except:
                        pass
            except:
                pass
        except:
            pass
        
        # Força fechamento via taskkill (como último recurso)
        subprocess.run('taskkill /f /im excel.exe', shell=True, stderr=subprocess.PIPE)
        logging.info("Todas as instâncias do Excel foram fechadas")
        time.sleep(3)  # Aguardar mais tempo para garantir que o Excel foi fechado
    except Exception as e:
        logging.warning(f"Aviso ao tentar fechar Excel: {e}")


def formatar_valor(valor):
    """
    Formata o valor removendo o '.0' no final se for um número inteiro.
    """
    if isinstance(valor, (int, float)):
        # Converte para inteiro se for um número sem parte decimal
        if valor == int(valor):
            return str(int(valor))
    return str(valor)


def executar_tarefa3(excel_path, linha):
    """
    Copia valores da tela, atualiza a planilha e interage com o sistema.
    """
    try:
        # 1. Copiar primeiro valor (descrição PT-BR) - Coluna C
        logging.info("Copiando descrição para a coluna C...")
        time.sleep(1)
        # Limpar a área de transferência para evitar dados antigos
        pyperclip.copy("")
        time.sleep(0.2)
        
        # Selecionar e copiar a descrição
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.5)
        pyautogui.hotkey("ctrl", "c")
        time.sleep(1)  # Aumentar tempo de espera para garantir que a cópia foi concluída
        
        # Tentar copiar até ter algo na área de transferência
        descricao = pyperclip.paste()
        retry_count = 0
        while not descricao and retry_count < 3:
            logging.warning("Descrição vazia, tentando novamente...")
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.5)
            pyautogui.hotkey("ctrl", "c")
            time.sleep(1)
            descricao = pyperclip.paste()
            retry_count += 1
            
        logging.info(f"Descrição copiada: {descricao[:50]}..." if len(descricao) > 50 else f"Descrição copiada: {descricao}")
        
        # 2. Pressionar Tab 9x para ir para o campo do NCM
        logging.info("Navegando para o campo NCM...")
        for i in range(9):
            pyautogui.press("tab")
            time.sleep(0.2)  # Aumentar tempo entre tabs
            logging.debug(f"Tab {i+1} de 9")
        
        # 3. Copiar segundo valor (NCM) - Coluna D
        logging.info("Copiando NCM para a coluna D...")
        # Limpar a área de transferência
        pyperclip.copy("")
        time.sleep(0.2)
        
        # Selecionar e copiar o NCM
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.5)
        pyautogui.hotkey("ctrl", "c")
        time.sleep(1)  # Aumentar tempo de espera
        
        # Tentar copiar até ter algo na área de transferência
        ncm = pyperclip.paste()
        retry_count = 0
        while not ncm and retry_count < 3:
            logging.warning("NCM vazio, tentando novamente...")
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.5)
            pyautogui.hotkey("ctrl", "c")
            time.sleep(1)
            ncm = pyperclip.paste()
            retry_count += 1
            
        logging.info(f"NCM copiado: {ncm}")
        
        # Verificação para garantir que descrição e NCM são diferentes
        if descricao == ncm and ncm.strip() != "":
            logging.warning("ALERTA: Descrição e NCM são idênticos. Isso parece um erro de cópia!")
            logging.warning("Tentando corrigir...")
            
            # Volta para o campo de descrição pressionando Shift+Tab 9 vezes
            for i in range(9):
                pyautogui.hotkey("shift", "tab")
                time.sleep(0.2)
            
            # Tenta copiar a descrição novamente
            pyperclip.copy("")
            time.sleep(0.2)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.5)
            pyautogui.hotkey("ctrl", "c")
            time.sleep(1)
            descricao = pyperclip.paste()
            logging.info(f"Nova tentativa de copiar descrição: {descricao[:50]}..." if len(descricao) > 50 else f"Nova tentativa de copiar descrição: {descricao}")
            
            # Volta para o campo NCM
            for i in range(9):
                pyautogui.press("tab")
                time.sleep(0.2)
                
            # Se ainda forem iguais, assume que houve um erro e não atualiza a planilha
            if descricao == ncm:
                logging.error("Falha ao distinguir descrição e NCM. Abortando atualização da planilha.")
                return False
        
        # 4. Ler valor da coluna E usando openpyxl (apenas leitura)
        valor_coluna_e = None
        
        try:
            # Primeiro, fechar quaisquer instâncias abertas do Excel
            fechar_todas_instancias_excel()
            
            # Usar openpyxl para leitura - é mais confiável para leitura
            wb_read = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
            ws_read = wb_read["SYSTEAM"]
            valor_coluna_e = ws_read.cell(row=linha, column=5).value
            logging.info(f"Valor lido da coluna E: {valor_coluna_e}")
            wb_read.close()
            
            # 5. Abrir novamente o arquivo, mas agora usando win32com para escrita
            fechar_todas_instancias_excel()
            time.sleep(3)  # Esperar mais tempo para garantir que o arquivo foi liberado
            
            # Tentar verificar e alterar atributos do arquivo se necessário
            try:
                import win32file
                import win32con
                
                # Verificar se o arquivo tem atributo somente leitura
                attrs = win32file.GetFileAttributes(excel_path)
                if attrs & win32con.FILE_ATTRIBUTE_READONLY:
                    logging.warning("Arquivo está marcado como somente leitura. Removendo atributo...")
                    win32file.SetFileAttributes(excel_path, attrs & ~win32con.FILE_ATTRIBUTE_READONLY)
            except Exception as e:
                logging.warning(f"Não foi possível verificar atributos do arquivo: {e}")
            
            # Usar COM para escrita - tem mais permissões em sistemas Windows
            logging.info("Abrindo Excel para escrita via COM...")
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            
            # Caminho absoluto é necessário para COM
            abs_path = os.path.abspath(excel_path)
            logging.info(f"Tentando abrir o arquivo: {abs_path}")
            
            # Tentar abrir o arquivo para escrita
            try:
                workbook = excel.Workbooks.Open(abs_path)
                sheet = workbook.Worksheets("SYSTEAM")
                
                # Converter linha para int para garantir
                linha_int = int(linha)
                
                # Debug - mostrar valores atuais antes da escrita
                valor_atual_c = sheet.Cells(linha_int, 3).Value
                valor_atual_d = sheet.Cells(linha_int, 4).Value
                logging.info(f"Valores atuais: C{linha_int}='{valor_atual_c}', D{linha_int}='{valor_atual_d}'")
                
                logging.info(f"Escrevendo descrição na célula C{linha_int}: '{descricao}'")
                sheet.Cells(linha_int, 3).Value = descricao
                
                logging.info(f"Escrevendo NCM na célula D{linha_int}: '{ncm}'")
                sheet.Cells(linha_int, 4).Value = ncm
                
                # Salvar o arquivo
                logging.info("Salvando alterações...")
                workbook.Save()
                
                # Verificar se foi salvo corretamente
                novo_valor_c = sheet.Cells(linha_int, 3).Value
                novo_valor_d = sheet.Cells(linha_int, 4).Value
                logging.info(f"Valores após salvar: C{linha_int}='{novo_valor_c}', D{linha_int}='{novo_valor_d}'")
                
                # Fechar workbook e Excel
                workbook.Close(SaveChanges=True)
                excel.Quit()
                
                logging.info("Dados salvos com sucesso via Excel COM")
                
            except Exception as e:
                logging.error(f"Erro ao salvar com Excel COM: {e}")
                try:
                    workbook.Close(SaveChanges=False)
                    excel.Quit()
                except:
                    pass
                return False
                
        except Exception as e:
            logging.error(f"Erro ao acessar planilha: {e}")
            return False
        
        # 6. Se tiver valor na coluna E, digitar no sistema
        if valor_coluna_e is not None and str(valor_coluna_e).strip() != "":
            valor_formatado = formatar_valor(valor_coluna_e)
            logging.info(f"Valor encontrado na coluna E: {valor_formatado}")
            for _ in range(14):
                pyautogui.press("tab")
                time.sleep(0.1)
            pyautogui.write(valor_formatado, interval=0.1)
            logging.info(f"Valor '{valor_formatado}' digitado após 14 tabs")
        else:
            logging.info("Nenhum valor encontrado na coluna E, pulando esta etapa")
        
        # 7. Localizar e clicar no botão usando OpenCV
        logging.info("Procurando botão 'clientes.PNG' com OpenCV...")
        button_pos = find_image_cv2("img\\clientes.PNG", confidence=0.7)
        if button_pos:
            pyautogui.click(button_pos)
            logging.info("Botão 'clientes.PNG' clicado com sucesso")
        else:
            logging.error("Não foi possível localizar o botão 'clientes.PNG'")
            return False
        
        logging.info("Tarefa 3 concluída com sucesso")
        return True

    except Exception as e:
        logging.error(f"Erro na tarefa 3: {e}")
        return False