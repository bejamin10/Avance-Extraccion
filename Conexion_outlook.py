import win32com.client # pip install pywin32
import os
import pandas as pd
import numpy as np
import re
from datetime import datetime
import Conexion_SQL as SQL

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)
messages = inbox.Items
messages.Sort("[ReceivedTime]", True)

remitente= "jhuaman@lockyasociados.com"
remitente_nombre = "Jhonatan Huaman"
palabra_clave_asunto = "Ambientadores"

for message in messages:
    try:

        if (remitente_nombre.lower() in message.SenderName.lower()): #and
            #palabra_clave_asunto.lower() in message.Subjet.lower()):
                
            print(f"Correo encontrado: {message.Subject} - {message.SenderEmailAddress}")

            #print(message.Body)
    
            break

    except Exception as e:
        print("Error al procesar un mensaje:", e)
else:
    print("No se encontró un correo que cumpla los criterios.")
 
message_body = message.Body
# message_body = '''Hola Equipo!,

# Nathaly Sanchez ha registrado el requerimiento de extracción Ambientadores, con las siguientes consideraciones:

# Fecha de entrega: 2025-12-02
# Canal de Extracción: AASS
# Cadena que Solicitó la Base: Spsa
# Tipo de Base: Base Mundo/Macro/Categoria
# Tipo de Venta: Piso + Online
# Tipo de Periodo: Periodo Retail
# Categorías: AMBIENTADORES
# Campos: CADENA, BANDERA, FORMATO, CLUSTER, ESTADO, AÑO, MES, MUNDO, MACRO, CATEGORIA, CODCATEGORIA, DESCRIPCIONGA, CODMATERIAL, CODBARRA, DESCRIPCIONCADENA, FABRICANTE, MARCA, MARCAPROPIA, TIPOVENTA, CANTIDAD, SOLES
# Periodos: Año: 2024-2025, Mes: 1 al 10

# Saludos,
# Gestion TI'''

datos_extraidos = {}

patterns = {
    "Campos": r"Campos:\s*(.+?)\n",
    "Cadena que Solicitó la Base": r"Cadena que Solicitó la Base:\s*(.+?)\n",
    "Año": r"Año:\s*(.+?),",
    "Mes": r"Mes:\s*(.+?)\n",
    "Semana Año": r"Semana Año:\s*(.+?)\n",
    "Categoria": r"Categorías:\s*(.+?)\n",
}

for key, pattern in patterns.items():
    match = re.search(pattern, message_body, re.IGNORECASE | re.DOTALL)
    
    if match:
        value = match.group(1).strip()
        
        if key == "Campos":
            datos_extraidos[key] = [value]
            
        elif key == "Año":
            value = value.replace("Periodos: ", "").strip()
            datos_extraidos[key] = [value]

        else:
            datos_extraidos[key] = [value]
            
    else:
        
        if key not in datos_extraidos:
             print(f"Advertencia: El campo '{key}' no fue encontrado.")


cadena_tabla = datos_extraidos['Cadena que Solicitó la Base'][0]
cadena_select = datos_extraidos['Campos'][0]
cadena_select_final = cadena_select.replace('CANTIDAD','').replace('SOLES','')[0:-4]
cadena_categoria = datos_extraidos['Categoria'][0]
cadena_fecha_año = datos_extraidos['Año'][0].split('-')
tabla = f'Reporte_{cadena_tabla.upper()}'


query = f"""SELECT top 10 {cadena_select_final}, SUM(CANTIDAD) AS CANTIDAD, SUM(SOLES) AS SOLES FROM Reporte_{cadena_tabla.upper()}
         WHERE CATEGORIA = '{cadena_categoria}' AND AÑO BETWEEN {cadena_fecha_año[0]} AND {cadena_fecha_año[1]} AND MES BETWEEN 1 AND 10
         GROUP BY {cadena_select_final}"""


conn = SQL.conectar_sql(SQL.server,SQL.database, SQL.user, SQL.password)

df = SQL.cargar_datos(conn, query)

print(df)

variable_nombre = 'Extracción N°135 - Suavizantes'

df.to_excel(f'{variable_nombre}.xlsx', index=False)


