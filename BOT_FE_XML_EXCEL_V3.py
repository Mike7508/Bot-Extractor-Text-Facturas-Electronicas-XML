import os
import re
from openpyxl import load_workbook
from datetime import datetime

# Obtener la ruta dinámica al escritorio y a la carpeta "Facturas Electrónicas"
desktop = os.path.join(os.path.expanduser("~"), "OneDrive - Grupo Coomeva\Escritorio")
base_folder = os.path.join(desktop, "Bot_Facturas_Electronicas_daaq1337")
# C:\Users\daaq1337\OneDrive - Grupo Coomeva\Escritorio\Bot_Facturas_Electronicas_daaq1337
# Configurar rutas dinámicas
xml_folder = os.path.join(base_folder, "xml")  # Carpeta XML dentro de "Bot_Facturas_Electronicas_daaq1337"
excel_file = os.path.join(base_folder, "control Arrendamientos 2024.xlsx")  # Archivo Excel dentro de "Bot_Facturas_Electronicas_daaq1337"

# Función para convertir una cadena a un número
def to_number(value):
    try:
        return float(value)  # Función para convertir valores del XML a números decimales
    except ValueError:
        return value  # Si no se puede convertir, se devuelve 0

# Función para convertir una cadena a una fecha
def to_date(value):
    try:
        date_object = datetime.strptime(value, '%Y-%m-%d').date()
        return date_object.strftime('%d/%m/%Y')
    except ValueError:
        return 0  # Si no se puede convertir, se devuelve 0

# Función para extraer datos con expresiones regulares
def extract_data_from_xml(xml_content):
    data = []
    
    # Expresiones regulares para cada dato
    regex_list = [
        r"<cbc:RegistrationName>(.*?)</cbc:RegistrationName>",                          # 0 Primer dato PROVEEDOR (H)
        r"<xades:SigningTime>(.*?)T",                                                   # 1 Fecha Factura (I)
        r">(\d+)</cbc:CompanyID>",                                                      # 2 Número de documento del Proveedor (J)
        r"<cbc:PayableAmount currencyID=\"COP\">(.*?)</cbc:PayableAmount>",             # 3 Valor Total (K)
        r"<cbc:LineExtensionAmount currencyID=\"COP\">(.*?)</cbc:LineExtensionAmount>", # 4 Valor antes de impuestos (L)
        r"<cbc:TaxAmount currencyID=\"COP\">(.*?)</cbc:TaxAmount>",                     # 5 IVA (M)
        r"<cbc:ParentDocumentID>(.*?)</cbc:ParentDocumentID>",                          # 6 Número Factura (O)
    ]
    
    # Extraer los datos usando las expresiones regulares
    for idx, regex in enumerate(regex_list):
        if regex:
            matches = re.findall(regex, xml_content)
            if idx in [0, 1, 2, 3, 4, 5, 6]:  # Datos con un único valor
                value = matches[0] if matches else 0
            else:
                value = 0
        
        # Convertir números o fechas según el índice
        if idx in [3, 4, 5]:  # Valor Total (K), Valor antes de impuestos (L) (números)
            value = to_number(value)
        if idx in [1]:  # Fecha Factura (I)
            value = to_date(value)
        
        data.append(value)
    
    return data

# Función para escribir los datos en el archivo Excel
def write_data_to_excel(data_rows, excel_file):
    wb = load_workbook(excel_file)
    ws = wb["Data"]
    
    # Encontrar la primera fila vacía
    first_empty_row = ws.max_row + 1
    
    # Mapeo de columnas para los datos
    column_mapping = {
        0: "H",  # Columna H -> Proveedor
        1: "I",  # Columna I -> Fecha Factura
        2: "J",  # Columna J ->  Nit número del Proveedor
        3: "K",  # Columna K -> Valor Total
        4: "L",  # Columna L -> Valor antes de impuestos
        5: "M",  # Columna M -> IVA
        6: "O",  # Columna O -> Número de Factura
    }
    
    for row_data in data_rows:
        for idx, value in column_mapping.items():
            column = column_mapping[idx]
            ws[f"{column}{first_empty_row}"] = row_data[idx]
        
        first_empty_row += 1
    
    # Guardar el archivo Excel
    wb.save(excel_file)

# Verificar que las carpetas y el archivo existan
if not os.path.exists(base_folder):
    os.makedirs(base_folder)  # Crear la carpeta base si no existe
if not os.path.exists(xml_folder):
    os.makedirs(xml_folder)  # Crear la carpeta XML si no existe
if not os.path.exists(excel_file):
    # Crear un nuevo archivo Excel si no existe
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    wb.save(excel_file)

# Lista para almacenar los datos extraídos de todos los archivos XML
all_data_rows = []

# Procesar cada archivo XML en la carpeta
for xml_file in os.listdir(xml_folder):
    if xml_file.endswith(".xml"):
        xml_path = os.path.join(xml_folder, xml_file)
        
        with open(xml_path, "r", encoding="utf-8") as file:
            xml_content = file.read()
        
        # Extraer los datos del archivo XML
        extracted_data = extract_data_from_xml(xml_content)
        all_data_rows.append(extracted_data)

# Escribir los datos extraídos al archivo Excel
write_data_to_excel(all_data_rows, excel_file)

print(f"Proceso completado. Datos escritos en {excel_file}.")
