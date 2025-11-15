# arquivo: tarefa0.py

import openpyxl

def get_next_pedido(excel_path):
    """
    Abre a planilha em excel_path, na aba 'SYSTEAM', e retorna o valor da coluna B
    na primeira linha, a partir da linha 8, cuja coluna Q não contenha 'ok'.
    Retorna None se não houver pedidos pendentes.
    """
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        ws = wb["SYSTEAM"]
        next_pedido = None
        
        # Verifica linha por linha e retorna o primeiro pedido sem "ok"
        for row in range(8, ws.max_row + 1):
            pedido = ws.cell(row=row, column=2).value
            status = ws.cell(row=row, column=17).value  # coluna Q (17)
            
            # Verificar se o pedido existe e se o status não é "ok"
            if pedido and (status is None or str(status).strip().lower() != "ok"):
                next_pedido = pedido
                break
        
        wb.close()
        return next_pedido
    except Exception as e:
        import logging
        logging.error(f"Erro ao buscar próximo pedido: {e}")
        return None