from openpyxl import load_workbook
from datetime import datetime, timedelta
import sys
import json

try:
    with open('data.json', 'r', encoding='utf-8') as arquivo:
        dados = json.load(arquivo)
except (json.JSONDecodeError, FileNotFoundError):
    print("Aviso: Arquivo vazio ou não encontrado. Inicializando novos dados.")
    sys.exit()


def set_hour(column, hour, ampm='PM'):
    try:
        hora = datetime.strptime(hour, "%H:%M")
        if(ampm.upper() == 'PM'):
            hora = hora + timedelta(hours=12)

        column.value = hora.time()
        column.number_format = 'hh:mm:ss AM/PM'
    except ValueError:
        column.value = hour

wb = load_workbook("ponto_referencia.xlsx")
aba = wb["Sistema"]
rows = aba.rows

linha = 1
index = 0
for row in rows:
    if(linha >= 5 and (index < len(dados))):
        row[0].value = dados[index]['data']
        row[1].value = dados[index]['dia_semana']
        set_hour(row[2], dados[index]['entrada'], 'AM')
        set_hour(row[3], dados[index]['inicio_intervalo'])
        set_hour(row[4], dados[index]['fim_intervalo'])
        set_hour(row[5], dados[index]['saida'])

        if((dados[index]['entrada'] == 'Folga') or (dados[index]['entrada'] == 'FOLGA')):
            row[6].value = 'Folga'
            row[7].value = 'Folga'
            row[8].value = 'Folga'
            row[9].value = 'Folga'
            row[10].value = 'Folga'

        index += 1

    linha += 1

wb.save("resultado.xlsx")
print("Dados inseridos com sucesso!")