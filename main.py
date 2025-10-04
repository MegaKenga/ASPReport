import openpyxl
from openpyxl.styles import PatternFill

from dotenv import load_dotenv
from dadata import Dadata
import os

load_dotenv()


LOAD_FROM = openpyxl.load_workbook('filetoadd.xlsx')
LOAD_FROM_SHEET = LOAD_FROM.active

LOAD_TO = openpyxl.load_workbook('maintemplate.xlsx')
LOAD_TO_SHEET = LOAD_TO.active

LOAD_ALLOWED = openpyxl.load_workbook('ASP_allowed.xlsx')
LOAD_ALLOWED_HOSPITALS = LOAD_ALLOWED['ЛПУ']
LOAD_ALLOWED_PARTNERS = LOAD_ALLOWED['Партнеры']

FILL_NOT_ALLOWED = PatternFill(fill_type="solid", start_color="f11b04")


def get_partner_by_inn(company_inn):
    inn = company_inn
    token = os.getenv('TOKEN')
    dadata = Dadata(token)
    result = dadata.find_by_id(name="party", query=str(inn))

    for name in result:
        return name['value']
    return None


REFS = []
QUANTITIES = []
HOSPITAL_INNS = []
PARTNER_INNS = []
ALLOWED_HOSPITALS = []
ALLOWED_PARTNERS = []


for column in LOAD_ALLOWED_HOSPITALS.iter_cols():
    column_name = column[0].value
    if column_name == "ИНН ЛПУ":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            ALLOWED_HOSPITALS.append(cell.value)


for column in LOAD_ALLOWED_PARTNERS.iter_cols():
    column_name = column[0].value
    if column_name == "ИНН субпартнера":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            ALLOWED_PARTNERS.append(cell.value)


for column in LOAD_FROM_SHEET.iter_cols():
    column_name = column[0].value
    if column_name == "Номенклатура.Артикул":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            REFS.append(cell.value)
    if column_name == "Количество":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            QUANTITIES.append(cell.value)
    if column_name == "Заказ клиента.Конечный заказчик (ЛПУ).ИНН":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            HOSPITAL_INNS.append(cell.value)
    if column_name == "Заказ клиента.Контрагент.ИНН":
        for i, cell in enumerate(column):
            if i == 0:
                continue
            PARTNER_INNS.append(cell.value)


for i, ref in enumerate(REFS):
    LOAD_TO_SHEET.cell(column=5, row=i+2).value = str(ref)

for i, qty in enumerate(QUANTITIES):
    LOAD_TO_SHEET.cell(column=7, row=i + 2).value = str(qty)

for i, hospital_inn in enumerate(HOSPITAL_INNS):
    LOAD_TO_SHEET.cell(column=8, row=i + 2).value = str(hospital_inn)
    if hospital_inn not in ALLOWED_HOSPITALS:
        LOAD_TO_SHEET.cell(column=8, row=i + 2).fill = FILL_NOT_ALLOWED

for i, partner_inn in enumerate(PARTNER_INNS):
    if not LOAD_TO_SHEET.cell(column=8, row=i + 2).value == partner_inn:
        LOAD_TO_SHEET.cell(column=13, row=i + 2).value = str(partner_inn)
        company_name = get_partner_by_inn(partner_inn)
        LOAD_TO_SHEET.cell(column=14, row=i + 2).value = str(company_name)
    else:
        partner_inn = None
    if partner_inn not in ALLOWED_PARTNERS and not None:
        LOAD_TO_SHEET.cell(column=13, row=i + 2).fill = FILL_NOT_ALLOWED


LOAD_TO.save('maintemplate1.xlsx')
LOAD_TO.close()
