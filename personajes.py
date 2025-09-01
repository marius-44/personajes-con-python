import os
import pandas as pd
from docxtpl import DocxTemplate

# Revisar el directorio activo del programa
print("Current Working Directory:", os.getcwd())

# Definir el archivo Word que servirá como plantilla
plantilla = DocxTemplate("plantilla-personajes.docx")

# Con Pandas, crear un Dataframe que contenga los datos de los personajes en la hoja de Excel dada
df_basico = pd.read_excel("datos-personajes.xlsx", sheet_name="Basico")
df_personalidad = pd.read_excel("datos-personajes.xlsx", sheet_name="Personalidad")
df_rol = pd.read_excel("datos-personajes.xlsx", sheet_name="Rol")

# Combinar DataFrames por la columna clave (en este caso "Nombre")
dataframe = df_basico.merge(df_personalidad, on="Nombre").merge(df_rol, on="Nombre")

# Ciclo For que creará documentos de Word para cada fila del dataframe y los asignará a las variables dadas en la plantilla de Word
for indice, fila in dataframe.iterrows():
    
    # Diccionario que se encarga de la correspondencia de variables con las filas del Dataframe
    diccionario = {
        "nombre":fila["Nombre"], "apodo":fila["Apodo"], "edad":fila["Edad"], "gen":fila["Género"],
        "alto":fila["Altura"], "peso":fila["Peso"],
        "color_cabello":fila["Color de Cabello"], "color_ojos":fila["Color de Ojos"], "complexion":fila["Complexión"],
        "ocupacion":fila["Ocupación"],
        "lugar_nac":fila["Lugar de Nacimiento"], "fecha_nac":fila["Fecha en Texto"],

        "frase":fila["Frase"],
        "rasgo_1":fila["Rasgo 1"], "rasgo_2":fila["Rasgo 2"], "rasgo_3":fila["Rasgo 3"], "rasgo_4":fila["Rasgo 4"],

        "rol":fila["Rol en historia"], "infancia":fila["Momento de la infancia"], "quiere":fila["¿Qué quiere?"], "necesita":fila["¿Qué necesita?"],

        "notas":fila["Notas"]
    }

    # Linea opcional, para imprimir cada instancia de diccionario y asegurar que se hizo bien
    #print(diccionario)
    
    # Renderizado de la plantilla para la creación de los nuevos documentos
    plantilla.render(diccionario)

    # Guardado de cada nuevo documento con un nombre en base a ciertas variables
    plantilla.save(f"{fila['Nombre']}.docx")
