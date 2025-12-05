import pyodbc
import string
import logging
import dotenv
from dotenv import load_dotenv
import os
import pandas as pd


load_dotenv(dotenv_path='credenciales.env')
server = os.getenv('server')
database = os.getenv('database')
user = os.getenv('usuario_bd')
password = os.getenv('password')

def conectar_sql(server, database, user, password):
    try:
        conn_str = (
            f'DRIVER={{ODBC Driver 17 for SQL Server}};'
            f'SERVER={server};'
            f'DATABASE={database};'
            f'UID={user};'
            f'PWD={password};'
            "TrustServerCertificate=yes;"
            "MARS_Connection=yes;"
        )
        
        conn = pyodbc.connect(conn_str, autocommit = True)
        logging.info("Conexión a SQL establecida")
        return conn
        
    except Exception as e:
        logging.error(f"Error al conectar a SQL con usuario/contraseña: {e}")
        raise


def cargar_datos(conn, query):
    cursor = conn.cursor()
    cursor.execute("SET NOCOUNT ON;")
    cursor.execute(query)
    columns = [c[0] for c in cursor.description]
    data = cursor.fetchall()
    return pd.DataFrame.from_records(data, columns=columns)


#prueba
if __name__ == "__main__":
    try:
        
        conexion = conectar_sql(server=server, database=database, user=user, password=password)

        query = """Select CADENA, BANDERA, FORMATO,CLUSTER, AÑO, MES, SEMANAANIO, MUNDO, MACRO, CATEGORIA, CODCATEGORIA, DESCRIPCIONGA, CODMATERIAL, CODBARRA, DESCRIPCIONCADENA, FABRICANTE, MARCA, MARCAPROPIA, TIPOVENTA, sum(CANTIDAD) AS CANTIDAD, sum(SOLES) AS SOLES
                    from Reporte_SPSA
                    where CATEGORIA = 'CANASTAS NAVIDEÑAS' AND AÑO BETWEEN 2024 AND 2025 AND SEMANAANIO = 47
                    GROUP BY CADENA, BANDERA, FORMATO,CLUSTER, AÑO, MES, SEMANAANIO, MUNDO, MACRO, CATEGORIA, CODCATEGORIA, DESCRIPCIONGA, CODMATERIAL, CODBARRA, DESCRIPCIONCADENA, FABRICANTE, MARCA, MARCAPROPIA, TIPOVENTA, CANTIDAD, SOLES
                    ORDER BY AÑO, MES, SEMANAANIO, CADENA, BANDERA, FORMATO,MUNDO, MACRO, CATEGORIA, CODCATEGORIA, DESCRIPCIONGA, CODMATERIAL, CODBARRA, DESCRIPCIONCADENA, FABRICANTE, MARCA, MARCAPROPIA, TIPOVENTA"""

        df = cargar_datos(conexion, query )
        
        conexion.close()

        print(df)

        df.to_excel("Extraccion 149.xlsx",index = False)
        
    except Exception as e:

        print("Excepcion", e)
        print("No se pudo ejecutar la query")