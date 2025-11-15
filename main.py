import os
import glob
import openpyxl
import logging
import pyautogui
import time
import sys
import subprocess
import win32com.client
import shutil
from datetime import datetime
from dotenv import load_dotenv

# Carregar variáveis de ambiente
load_dotenv()

from tarefa0 import get_next_pedido
from tarefa1 import abrir_programa, realizar_login
from tarefa2 import acessar_modulo_itens
from tarefa3 import executar_tarefa3, fechar_todas_instancias_excel
from tarefa4 import executar_tarefa4
from tarefa5 import executar_tarefa5

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

def fechar_programa():
    """
    Fecha o programa Distri.exe de forma mais robusta.
    """
    try:
        logging.info("Iniciando fechamento do programa Distri.exe...")
        
        # Método 1: Alt+F4
        logging.info("Tentativa 1: Fechando com Alt+F4...")
        pyautogui.hotkey('alt', 'f4')
        time.sleep(1)
        
        # Verificar diálogos de confirmação
        try:
            sim_pos = pyautogui.locateOnScreen("img\\sim.PNG", confidence=0.7)
            if sim_pos:
                pyautogui.click(sim_pos)
                logging.info("Botão 'Sim' clicado")
            else:
                # Tentar confirmar com Tab + Enter
                pyautogui.press('tab')
                time.sleep(0.2)
                pyautogui.press('enter')
                logging.info("Tab + Enter pressionados")
        except:
            pass
        
        time.sleep(2)
        
        # Verificar se o processo ainda está rodando
        import psutil
        distri_processes = []
        for proc in psutil.process_iter(['pid', 'name']):
            if proc.info['name'] and 'distri.exe' in proc.info['name'].lower():
                distri_processes.append(proc)
        
        if distri_processes:
            logging.warning(f"Encontrados {len(distri_processes)} processos Distri ainda ativos")
            
            # Método 2: Forçar fechamento via taskkill
            logging.info("Tentativa 2: Forçando fechamento via taskkill...")
            subprocess.run('taskkill /f /im distri.exe', shell=True, capture_output=True)
            time.sleep(2)
            
            # Verificar novamente
            distri_processes = []
            for proc in psutil.process_iter(['pid', 'name']):
                if proc.info['name'] and 'distri.exe' in proc.info['name'].lower():
                    distri_processes.append(proc)
            
            if distri_processes:
                # Método 3: Terminar processo diretamente
                logging.info("Tentativa 3: Terminando processos diretamente...")
                for proc in distri_processes:
                    try:
                        proc.terminate()
                        proc.wait(timeout=5)
                    except:
                        try:
                            proc.kill()
                        except:
                            pass
        
        logging.info("Programa Distri.exe fechado com sucesso")
        return True
        
    except Exception as e:
        logging.error(f"Erro ao fechar o programa: {e}")
        return False

def mover_planilha_processada(excel_path):
    """
    Move a planilha processada para a pasta de processados, dentro de uma subpasta com a data atual.
    """
    try:
        # Fechar todas as instâncias do Excel para garantir
        fechar_todas_instancias_excel()
        time.sleep(1) # Reduzido de 2s para 1s
        
        # Obter o nome do arquivo sem o caminho
        file_name = os.path.basename(excel_path)
        file_base, file_ext = os.path.splitext(file_name)
        
        # Criar o novo nome com "ok" no final
        new_file_name = f"{file_base}_ok{file_ext}"
        
        # Caminho base de destino
        dest_base_folder = os.getenv('PROCESSADOS_FOLDER')
        
        # Criar subpasta com a data atual (formato: AAAA-MM-DD)
        today_str = datetime.now().strftime("%Y-%m-%d")
        dest_folder = os.path.join(dest_base_folder, today_str)
        
        # Garantir que a pasta de destino existe
        if not os.path.exists(dest_folder):
            os.makedirs(dest_folder)
            
        # Mover o arquivo (cortar e colar)
        dest_path = os.path.join(dest_folder, new_file_name)
        logging.info(f"Movendo planilha processada para: {dest_path}")
        shutil.move(excel_path, dest_path)
        
        logging.info(f"Planilha movida com sucesso para: {dest_path}")
        return True
    except Exception as e:
        logging.error(f"Erro ao mover planilha processada: {e}")
        return False

def atualizar_status_ok(excel_path, linha):
    """
    Atualiza o status para 'ok' na coluna Q da planilha.
    """
    try:
        # Fechar todas as instâncias do Excel para garantir
        fechar_todas_instancias_excel()
        time.sleep(1) # Reduzido de 2s para 1s
        
        # Usar COM para escrita no Excel
        logging.info(f"Atualizando status para 'ok' na linha {linha}, coluna Q...")
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Abrir planilha com caminho absoluto
        abs_path = os.path.abspath(excel_path)
        workbook = excel.Workbooks.Open(abs_path)
        sheet = workbook.Worksheets("SYSTEAM")
        
        # Atualizar o status
        linha_int = int(linha)
        sheet.Cells(linha_int, 17).Value = "ok"  # Coluna Q (17)
        
        # Salvar e fechar
        workbook.Save()
        workbook.Close(SaveChanges=True)
        excel.Quit()
        
        logging.info(f"Status atualizado para 'ok' na linha {linha}, coluna Q")
        return True
    except Exception as e:
        logging.error(f"Erro ao atualizar status: {e}")
        try:
            workbook.Close(SaveChanges=False)
            excel.Quit()
        except:
            pass
        return False

def obter_pedido_e_empresa(excel_path):
    """
    Obtém o próximo pedido pendente e sua respectiva empresa.
    
    Returns:
        tuple: (pedido, linha, empresa) se houver pedido pendente, (None, None, None) caso contrário
    """
    # Obter o próximo pedido
    pedido = get_next_pedido(excel_path)
    if pedido is None:
        return None, None, None
    
    # Encontrar a linha e empresa correspondentes
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb["SYSTEAM"]
    linha = None
    empresa = None
    for row in range(8, ws.max_row + 1):
        if ws.cell(row=row, column=2).value == pedido:
            linha = row
            empresa = ws.cell(row=row, column=1).value
            break
    wb.close()
    
    if linha is None or empresa is None:
        logging.error(f"Não foi possível encontrar a linha ou empresa para o pedido {pedido}.")
        return None, None, None
        
    logging.info(f"Próximo pedido: {pedido} (linha {linha}, empresa {empresa})")
    return pedido, linha, empresa

def processar_pedido(excel_path, pedido, linha, empresa, programa_aberto=False):
    """
    Processa um único pedido.
    
    Args:
        excel_path (str): Caminho do arquivo Excel
        pedido (str): Número do pedido
        linha (int): Linha na planilha
        empresa (str): Código da empresa
        programa_aberto (bool): Se o programa já está aberto
        
    Returns:
        tuple: (sucesso, empresa_processada, programa_aberto)
    """
    try:
        if not programa_aberto:
            # Tarefa1: abrir programa e realizar login
            if not abrir_programa():
                logging.error("Não consegui abrir o Distri.exe; abortando.")
                return False, empresa, False
            realizar_login(empresa)
            
            # Tarefa2: acessar módulo de itens e digitar pedido
            if not acessar_modulo_itens(pedido):
                logging.error("Falha ao acessar o módulo de itens; abortando.")
                return False, empresa, False
        else:
            # Se o programa já está aberto, apenas digite o pedido e pressione F11
            logging.info(f"Continuando com o programa aberto. Digitando o pedido {pedido}...")
            pyautogui.write(str(pedido), interval=0.05)  # Reduzido o intervalo para 0.05s
            time.sleep(0.3)  # Reduzido
            pyautogui.press("f11")
            time.sleep(1.5)  # Reduzido de 3s para 1.5s

        # Tarefa3: copiar valores da tela e atualizar planilha
        if not executar_tarefa3(excel_path, linha):
            logging.error("Falha na tarefa 3; abortando.")
            return False, empresa, True
            
        # Tarefa4: processar colunas 6 e 7 e realizar navegação
        if not executar_tarefa4(excel_path, linha):
            logging.error("Falha na tarefa 4; abortando.")
            return False, empresa, True
            
        # Tarefa5: processar campos bruto, cadastrar KG e processar unidades
        if not executar_tarefa5(excel_path, linha):
            logging.error("Falha na tarefa 5; abortando.")
            return False, empresa, True

        # Atualizar o status para "ok" na coluna Q
        if not atualizar_status_ok(excel_path, linha):
            logging.warning("Não foi possível atualizar o status para 'ok', mas o processamento foi concluído.")
            
        logging.info(f"Pedido {pedido} concluído com sucesso.")
        return True, empresa, True
    
    except Exception as e:
        logging.error(f"Erro ao processar pedido {pedido}: {e}")
        return False, empresa, True

if __name__ == "__main__":
    try:
        # Pasta onde estão as planilhas
        folder = os.getenv('PLANILHAS_FOLDER')

        # Localiza o arquivo .xlsx mais recente
        pattern = os.path.join(folder, "*.xlsm")
        files = glob.glob(pattern)
        if not files:
            logging.error(f"Nenhum arquivo .xlsx encontrado em {folder}")
            exit(1)

        latest_file = max(files, key=os.path.getmtime)
        excel_path = latest_file
        logging.info(f"Usando a planilha: {excel_path}")

        # VariÃ¡veis de controle
        programa_aberto = False
        empresa_atual = None
        
        while True:
            # Obter prÃ³ximo pedido
            pedido, linha, empresa = obter_pedido_e_empresa(excel_path)
            
            # Se nÃ£o houver mais pedidos, finalizar
            if pedido is None:
                logging.info("Nenhum pedido pendente encontrado.")
                
                # Move a planilha para a pasta de processados com estrutura de pasta por data
                if mover_planilha_processada(excel_path):
                    logging.info("Planilha movida para pasta de processados com sucesso.")
                else:
                    logging.error("Falha ao mover planilha para pasta de processados.")
                    
                logging.info("Encerrando o robÃ´, nÃ£o hÃ¡ mais pedidos pendentes.")
                
                # Fechar o programa se estiver aberto
                if programa_aberto:
                    fechar_programa()
                
                exit(0)
            
            # Verificar se Ã© da mesma empresa para otimizar o processo
            if empresa_atual is not None and empresa == empresa_atual and programa_aberto:
                logging.info(f"Pedido {pedido} Ã© da mesma empresa ({empresa}). Continuando sem fechar o programa.")
                reutilizar_programa = True
            else:
                if programa_aberto:
                    # Se mudar de empresa, fechar o programa
                    logging.info(f"MudanÃ§a de empresa: {empresa_atual} -> {empresa}. Fechando programa.")
                    fechar_programa()
                reutilizar_programa = False
                programa_aberto = False
            
            # Processar o pedido
            sucesso, empresa_processada, programa_aberto = processar_pedido(
                excel_path, pedido, linha, empresa, programa_aberto=reutilizar_programa
            )
            
            # Atualizar empresa atual
            empresa_atual = empresa_processada
            
            if not sucesso:
                logging.error(f"Falha ao processar o pedido {pedido}. Tentando continuar com o prÃ³ximo.")
                # Se falhou, tentar fechar o programa para comeÃ§ar fresco no prÃ³ximo
                if programa_aberto:
                    fechar_programa()
                    programa_aberto = False
    
    except Exception as e:
        logging.error(f"Erro nÃ£o tratado no script principal: {e}")
        exit(1)