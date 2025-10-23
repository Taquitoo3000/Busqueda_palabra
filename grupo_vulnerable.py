import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
import seaborn as sns

def cargar_tablas_base():
    archivo_access = 'D:/concentrado 2000-2025.mdb'
    try:
        import pyodbc
        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            r'DBQ=' + archivo_access + ';'
        )
        conn = pyodbc.connect(conn_str)
        quejas = pd.read_sql("SELECT * FROM [Quejas]", conn)
        expediente = pd.read_sql("SELECT * FROM [Expediente]", conn)
        recomendaciones = pd.read_sql("SELECT * FROM [Recomendaciones]", conn)
        norecomendaciones = pd.read_sql("SELECT * FROM [NoRecomendaciones]", conn)
        q_motivo = pd.read_sql("SELECT * FROM [Quejas_Motivos]", conn)
        q_ampliado = pd.read_sql("SELECT * FROM [Quejosos_Ampliado]", conn)
        conn.close()
        print("Tablas base cargadas desde Access")
        return quejas, expediente, recomendaciones, norecomendaciones, q_motivo, q_ampliado
    except Exception as e:
        print(f"Error al conectar con Access: {e}")
        return

def crear_ficha_001_expedientes(quejas, expediente):
    # Hacer el JOIN entre Quejas y Expediente por medio del ID .Expediente
    ficha_001 = pd.merge(
        quejas,
        expediente,
        left_on='Expediente',
        right_on='Expediente',
        how='inner',
        suffixes=('', '_expediente')
    )
    ficha_001 = ficha_001[ficha_001['Expediente'].str.contains('/2025', na=False)]
    ficha_001 = ficha_001.sort_values(['FechaInicio', 'Expediente'])
    return ficha_001

def crear_ficha_001_expedientes2(ficha_001):
    columnas = [
        'Expediente', 
        'SubProcu', 
        'FechaInicio', 
        'LugarProcedencia', 
        'Recepcion', 
        'Conclusión', 
        'F_Conclusion', 
        'Organismo emisor', 
        'Alias_Conclusión', 
        'Alias_expediente', 
        'GrupoVulnerable'
    ]
    df = ficha_001[columnas].drop_duplicates()
    return df
def consolidar_expedientes(df_period):
    agg_dict = {
        'Nombre': lambda x: ', '.join(x.dropna().unique()),
        'Quejoso/Agraviado': lambda x: ', '.join(x.dropna().unique()),
        'FechaInicio': 'first',
        'Conclusión': 'first',
        'F_Conclusion': 'first',
        'Autoridad': lambda x: ', '.join(x.dropna().unique()),
        'AliasDependencia': lambda x: ', '.join(x.dropna().unique()),
        'Hecho': lambda x: ' | '.join(x.dropna().unique()),
        'Motivo': lambda x: ' | '.join(x.dropna().unique())
    }
    for col in df_period.columns:
        if col not in agg_dict and col != 'Expediente':
            if df_period[col].dtype == 'object':
                agg_dict[col] = lambda x: ', '.join(str(val) for val in x.dropna().unique() if val not in ['', None])
            else:
                agg_dict[col] = 'first'
    df_consolidado = df_period.groupby('Expediente').agg(agg_dict).reset_index()
    return df_consolidado

# CARGAR Y PROCESAR DATOS
grupo='defen'
print("Cargando tablas base desde Access...")
quejas, expediente, recomendaciones, norecomendaciones, q_motivo, q_ampliado = cargar_tablas_base()
ficha_001 = crear_ficha_001_expedientes(quejas, expediente)
df = ficha_001.copy()
print("="*60)
print("COLUMNAS EXPEDIENTES")
print(df.columns.to_list())
df2 = crear_ficha_001_expedientes2(ficha_001)

# Filtro para periodistas
df_grupo = df[
    df['Observaciones'].str.contains(grupo, case=False, na=False)
]
df_grupo = pd.merge(
    df_grupo,
    q_motivo,
    left_on='Expediente',
    right_on='Expediente',
    how='left',
    suffixes=('', '_motivo')
)
df_grupo = pd.merge(
    df_grupo,
    q_ampliado,
    left_on='Expediente',
    right_on='Expediente',
    how='left',
    suffixes=('', '_ampliado')
)
df_grupo = df_grupo[
    ['Expediente', 'Nombre', 'Quejoso/Agraviado',
     'FechaInicio', 'Conclusión', 'F_Conclusion', 'Autoridad',
     'AliasDependencia','Hecho', 'Motivo']
    ].drop_duplicates()
df_grupo = df_grupo.reset_index(drop=True)
df_grupo = consolidar_expedientes(df_grupo)
df['FechaInicio'] = pd.to_datetime(df['FechaInicio'], format='%d/%m/%Y')
df['F_Conclusion'] = pd.to_datetime(df['F_Conclusion'], format='%d/%m/%Y')
print("="*60)
print(f"Expedientes con {grupo} : {df_grupo.shape[0]}")
df_grupo.to_excel(f'{grupo}.xlsx', index=False)