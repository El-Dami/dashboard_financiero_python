import yfinance as yf
import pandas as pd
import matplotlib.pyplot as plt
import os
import numpy as np
from datetime import datetime
from tqdm import tqdm
import xlsxwriter  
import logging


fecha= datetime.now()


# Crear la carpeta "finanzas" en el escritorio si no existe
desktop = os.path.join(os.path.expanduser("~"), "Desktop")
folder_path = os.path.join(desktop, "finanzas_prueba")
if not os.path.exists(folder_path):
    os.makedirs(folder_path)
carpeta_diaria = os.path.join(folder_path  ,f"Analisis_diario{fecha.strftime('%d-%m-%Y')}")
if not os.path.exists(carpeta_diaria):
    os.makedirs(carpeta_diaria)

# Crear un archivo Excel llamado "cc.xlsx"
excel_path = os.path.join(carpeta_diaria, "archivo_excel_prueba.xlsx")

# --- FUNCIONES DE ANÁLISIS ---
def asegurar_hoja(writer, nombre):
    if nombre[:31] not in writer.sheets:
        worksheet = writer.book.add_worksheet(nombre[:31])
        writer.sheets[nombre[:31]] = worksheet
    return writer.sheets[nombre[:31]]

def calcular_estadisticas(hoja):
    return pd.DataFrame({
        'Media': hoja.mean(),
        'Mediana': hoja.median(),
        'Desvío Estándar': hoja.std(),
        'Percentil 25': hoja.quantile(0.25),
        'Percentil 75': hoja.quantile(0.75),
        'Coef. de Variación': hoja.std() / hoja.mean()
    }).T

def graficar_individuales(hoja, ticker, nombre_hoja, carpeta_salida, writer):
    fig, ax = plt.subplots(figsize=(8, 4))
    hoja['Retorno Acumulado'].plot(ax=ax, title=f'Retorno Acumulado - {nombre_hoja}')
    ax.set_xlabel('Fecha')
    ax.set_ylabel('Retorno acumulado')
    plt.tight_layout()
    fig_path_acum = os.path.join(carpeta_salida, f'{ticker}_retorno_acumulado.png')
    plt.savefig(fig_path_acum)
    plt.close()

    fig, ax = plt.subplots(figsize=(8, 4))
    hoja['Retorno Diario'].plot(ax=ax, title=f'Retorno Diario - {nombre_hoja}', color='orange')
    ax.set_xlabel('Fecha')
    ax.set_ylabel('Retorno diario')
    promedio = hoja['Retorno Diario'].mean().item()
    plt.axhline(promedio, color='gray', linestyle='--', label='Promedio')
    plt.legend()
    plt.tight_layout()
    fig_path_diario = os.path.join(carpeta_salida, f'{ticker}_retorno_diario.png')
    plt.savefig(fig_path_diario)
    plt.close()

    worksheet = asegurar_hoja(writer, nombre_hoja)
    worksheet.insert_image('J2', fig_path_acum)
    worksheet.insert_image('J20', fig_path_diario)

# --- INICIO DEL ANÁLISIS COMPLETO ---

cedears_growth = ['AAPL', 'AMZN', 'TSLA']
cedears_value = ['KO', 'JNJ', 'PG']
cedears_paises_emergentes = ['BABA', 'EWZ', 'TSM']
etf = ['SPY']
tickers = cedears_growth + cedears_value + etf + cedears_paises_emergentes

categorias = {t: 'Growth' for t in cedears_growth}
categorias.update({t: 'Value' for t in cedears_value})
categorias.update({t: 'ETF' for t in etf})
categorias.update({t: 'Paises Emergentes' for t in cedears_paises_emergentes})

fecha_fin = datetime.now().strftime('%Y-%m-%d')
#year= input("Ingrese la cantidad de años para el análisis")
fecha_inicio = (datetime.now() - pd.DateOffset(years=3)).strftime('%Y-%m-%d')  # Últimos 3 años

precios = pd.DataFrame()
resultados = {}
resumen = pd.DataFrame()

writer = pd.ExcelWriter(excel_path, engine='xlsxwriter')

# --- Barra de Progreso ---
with tqdm(total=len(tickers), desc='Análisis de CEDEARs', unit='ticker') as pbar:
    for ticker in tickers:
        try:
            df = yf.download(ticker, start=fecha_inicio, end=fecha_fin)[['Close']]
            if df.empty:
                print(f" Sin datos: {ticker}")
                continue
            df = df.rename(columns={'Close': ticker})
            precios = pd.concat([precios, df], axis=1)
            

            retornos = df.pct_change().dropna()
            ret_acum = (1 + retornos).cumprod() - 1
            volatilidad = retornos.rolling(window=20).std() * (252**0.5)  # Anualización de la volatilidad

            hoja = pd.concat([
                df,
                retornos.rename(columns={ticker: 'Retorno Diario'}),
                ret_acum.rename(columns={ticker: 'Retorno Acumulado'}),
                volatilidad.rename(columns={ticker: 'Volatilidad'})
            ], axis=1)

            hoja.to_excel(writer, sheet_name=ticker[:31])
            stats = calcular_estadisticas(hoja)
            stats.to_excel(writer, sheet_name=ticker[:31], startrow=len(hoja) + 3)

            graficar_individuales(hoja, ticker, ticker, carpeta_diaria, writer)

            resultados[ticker] = {
                'Retorno Total (%)': round(ret_acum.iloc[-1].item() * 100, 2),
                'Volatilidad Anual (%)': round(volatilidad.mean().item() * 100, 2)
            }
            pbar.update(1)  # Actualiza la barra de progreso por cada ticker
        except Exception as e:
            print(f" Error con {ticker}: {e}")

#print(precios)


# Crear hoja resumen
resumen = pd.DataFrame(resultados).T
resumen['Categoría'] = resumen.index.map(lambda x: categorias.get(x, 'Sin Categoría'))
resumen.to_excel(writer, sheet_name='Resumen')


# prueba de hoja de precios
precios.to_excel(writer, sheet_name='Precios Diarios')


# --- PARÁMETROS ---
tasa_libre_riesgo = 0.04  # 4% anual

# Calcular rendimientos esperados (anuales)
rendimientos_esperados = precios.pct_change().mean() * 252
rendimientos_esperados = rendimientos_esperados[:len(tickers)]
rendimientos_esperados.to_excel(writer, sheet_name='Rendimientos Esperados')

# Matriz de varianza-covarianza (anual)
matriz_covarianza = precios.pct_change().cov() * 252
# print("mmmmmmmmmmmmm", matriz_covarianza, "mmmmmmmmmmmmmmmmmm")
matriz_covarianza.to_excel(writer, sheet_name='Matriz Covarianza')

# Número de activos
num_activos = len(tickers)

# print("________________", precios, "________________")

# --- SIMULACIÓN DE MONTE CARLO ---
np.random.seed(42)
portafolios = []

for _ in range(10000):
    pesos = np.random.random(num_activos)
    pesos /= np.sum(pesos)

    rendimiento = np.sum(pesos * rendimientos_esperados)
    riesgo = np.sqrt(np.dot(pesos.T, np.dot(matriz_covarianza, pesos)))
    sharpe = (rendimiento - tasa_libre_riesgo) / riesgo

    portafolios.append([rendimiento, riesgo, sharpe, pesos])

# Convertir a DataFrame
portafolios_df = pd.DataFrame(portafolios, columns=['Rendimiento', 'Riesgo', 'Sharpe', 'Pesos'])
# Calcular ratio de Sharpe para todos los portafolios
portafolios_df['Sharpe'] = portafolios_df['Rendimiento'] / portafolios_df['Riesgo']



# --- IDENTIFICAR CARTERAS CLAVE ---
cartera_max_rendimiento = portafolios_df.iloc[portafolios_df['Rendimiento'].idxmax()]
cartera_min_riesgo = portafolios_df.iloc[portafolios_df['Riesgo'].idxmin()]
cartera_tangente = portafolios_df.iloc[portafolios_df['Sharpe'].idxmax()]
# print("mmmmmmmmmmmmmmm", cartera_max_rendimiento, "mmmmmmmmmmmmmmmmmm")
# print("mmmmmmmmmmmmmmm", np.array(cartera_max_rendimiento), "mmmmmmmmmmmmmmmmmm")


# --- GRAFICAR FRONTERA EFICIENTE ---
fig, ax = plt.subplots(figsize=(12, 6))

sc = ax.scatter(
    portafolios_df['Riesgo'], portafolios_df['Rendimiento'],
    c=portafolios_df['Sharpe'], cmap='viridis', alpha=0.7
)
cbar = plt.colorbar(sc, label='Ratio de Sharpe')

# Formato en porcentaje
ax.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: f'{x*100:.1f}%'))
ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda y, _: f'{y*100:.1f}%'))

# Etiquetas y título
ax.set_xlabel('Riesgo (Volatilidad Anual %)')
ax.set_ylabel('Rendimiento Esperado Anual (%)')
ax.set_title('Frontera Eficiente con Portafolio Tangente y CML')

# Agregar carteras clave
ax.scatter(cartera_max_rendimiento['Riesgo'], cartera_max_rendimiento['Rendimiento'], color='red', marker='*', s=200, label='Máximo Rendimiento')
ax.scatter(cartera_min_riesgo['Riesgo'], cartera_min_riesgo['Rendimiento'], color='blue', marker='*', s=200, label='Mínimo Riesgo')
ax.scatter(cartera_tangente['Riesgo'], cartera_tangente['Rendimiento'], color='gold', marker='*', s=200, label='Portafolio Tangente')

# Activo libre de riesgo
ax.scatter(0, tasa_libre_riesgo, color='black', marker='o', s=100, label='Activo Libre de Riesgo')

# Línea del mercado de capitales (CML)
x_vals = np.linspace(0, cartera_tangente['Riesgo'], 100)
y_vals = tasa_libre_riesgo + cartera_tangente['Sharpe'] * x_vals
ax.plot(x_vals, y_vals, color='black', linestyle='--', label='CML')

ax.legend()
plt.tight_layout()

# Guardar gráfico
fig_path = os.path.join(carpeta_diaria, 'frontera_eficiente.png')
plt.savefig(fig_path)
plt.close()

# Insertar gráfico en hoja Excel


hoja_comp = asegurar_hoja(writer, 'Resumen')
hoja_comp.insert_image('J2', fig_path)

# --- GRAFICAR MATRIZ DE COVARIANZA ---

matriz_cov_path = os.path.join(carpeta_diaria, 'matriz_covarianza.png')
fig, ax = plt.subplots(figsize=(12, 6))

# Mostrar la matriz
cax = ax.imshow(matriz_covarianza, cmap='coolwarm', interpolation='none')

# Título y colorbar
ax.set_title('Matriz de Covarianza de los Activos')
fig.colorbar(cax)

# Etiquetas de los ejes
ax.set_xticks(range(len(tickers)))
ax.set_yticks(range(len(tickers)))
ax.set_xticklabels(tickers, rotation=45, ha='right')
ax.set_yticklabels(tickers)

plt.tight_layout()
plt.savefig(matriz_cov_path)
plt.close()

hoja_comp.insert_image('J30', matriz_cov_path)


# --- HEATMAP SOLO PARA LAS CARTERAS CLAVE ---
# Creamos DataFrame con los pesos de cada cartera
import seaborn as sns
pesos_clave_df = pd.DataFrame([
    cartera_max_rendimiento['Pesos'],
    cartera_min_riesgo['Pesos'],
    cartera_tangente['Pesos']
], columns=tickers, index=['Máx Rendimiento', 'Mín Riesgo', 'Tangente'])

# Ruta para guardar la imagen
heatmap_path = os.path.join(carpeta_diaria, 'heatmap_portafolios_clave.png')

# Graficos
plt.figure(figsize=(10, 4))
sns.heatmap(pesos_clave_df, annot=True, cmap='YlGnBu', cbar=True, fmt='.2f')
plt.title('Distribución de Pesos - Portafolios Clave')
plt.xlabel('Activo')
plt.ylabel('Portafolio')
plt.tight_layout()
plt.savefig(heatmap_path)
plt.close()

# Insertar en Excel
hoja_comp.insert_image('J58', heatmap_path)


######################################################################

# --- HOJA DE RESUMEN DEL PORTAFOLIO TANGENTE ---
resumen_hoja = asegurar_hoja(writer, 'Portafolio Tangente')

# Datos del portafolio tangente
pesos_tangente = dict(zip(tickers, cartera_tangente['Pesos']))
resumen_data = {
    'Indicador': ['Rendimiento Anual (%)', 'Riesgo Anual (%)', 'Ratio de Sharpe'],
    'Valor': [
        cartera_tangente['Rendimiento'] * 100,
        cartera_tangente['Riesgo'] * 100,
        cartera_tangente['Sharpe']
    ]
}
resumen_df = pd.DataFrame(resumen_data)

# Top 5 portafolios por Sharpe
top_5 = portafolios_df.sort_values(by='Sharpe', ascending=False).head(5).copy()
top_5_pesos = top_5['Pesos'].apply(lambda x: dict(zip(tickers, x)))

# Insertar tabla resumen
resumen_hoja.write('B2', 'Resumen Portafolio Tangente')
resumen_hoja.write('B4', 'Pesos del Portafolio:')
for idx, (activo, peso) in enumerate(pesos_tangente.items()):
    resumen_hoja.write(idx + 5, 2, activo)
    resumen_hoja.write(idx + 5, 3, round(peso, 4))

# Insertar indicadores
resumen_hoja.write(len(pesos_tangente) + 7, 2, 'Indicadores del Portafolio Tangente:')
for idx, row in resumen_df.iterrows():
    resumen_hoja.write(len(pesos_tangente) + 8 + idx, 2, row['Indicador'])
    resumen_hoja.write(len(pesos_tangente) + 8 + idx, 3, round(row['Valor'], 4))

# Insertar top 5 portafolios
start_row = len(pesos_tangente) + 13
resumen_hoja.write(start_row, 2, 'Top 5 Portafolios por Sharpe:')
resumen_hoja.write(start_row + 1, 2, 'Sharpe')
resumen_hoja.write(start_row + 1, 3, 'Rendimiento (%)')
resumen_hoja.write(start_row + 1, 4, 'Riesgo (%)')

for idx, (_, row) in enumerate(top_5.iterrows()):
    resumen_hoja.write(start_row + 2 + idx, 2, round(row['Sharpe'], 4))
    resumen_hoja.write(start_row + 2 + idx, 3, round(row['Rendimiento'] * 100, 2))
    resumen_hoja.write(start_row + 2 + idx, 4, round(row['Riesgo'] * 100, 2))


# --- HOJA: RESUMEN DE CARTERA DE MÁXIMO RENDIMIENTO ---
hoja_max_rend = asegurar_hoja(writer, 'Máximo Rendimiento')
pesos_max = dict(zip(tickers, cartera_max_rendimiento['Pesos']))
resumen_max = {
    'Indicador': ['Rendimiento Anual (%)', 'Riesgo Anual (%)', 'Ratio de Sharpe'],
    'Valor': [
        cartera_max_rendimiento['Rendimiento'] * 100,
        cartera_max_rendimiento['Riesgo'] * 100,
        cartera_max_rendimiento['Sharpe']
    ]
}
resumen_max_df = pd.DataFrame(resumen_max)

hoja_max_rend.write('B2', 'Resumen Cartera de Máximo Rendimiento')
hoja_max_rend.write('B4', 'Pesos del Portafolio:')
for idx, (activo, peso) in enumerate(pesos_max.items()):
    hoja_max_rend.write(idx + 5, 2, activo)
    hoja_max_rend.write(idx + 5, 3, round(peso, 4))

hoja_max_rend.write(len(pesos_max) + 7, 2, 'Indicadores:')
for idx, row in resumen_max_df.iterrows():
    hoja_max_rend.write(len(pesos_max) + 8 + idx, 2, row['Indicador'])
    hoja_max_rend.write(len(pesos_max) + 8 + idx, 3, round(row['Valor'], 4))


# --- HOJA: RESUMEN DE CARTERA DE MÍNIMO RIESGO ---
hoja_min_riesgo = asegurar_hoja(writer, 'Mínimo Riesgo')
pesos_min = dict(zip(tickers, cartera_min_riesgo['Pesos']))
resumen_min = {
    'Indicador': ['Rendimiento Anual (%)', 'Riesgo Anual (%)', 'Ratio de Sharpe'],
    'Valor': [
        cartera_min_riesgo['Rendimiento'] * 100,
        cartera_min_riesgo['Riesgo'] * 100,
        cartera_min_riesgo['Sharpe']
    ]
}
resumen_min_df = pd.DataFrame(resumen_min)

hoja_min_riesgo.write('B2', 'Resumen Cartera de Mínimo Riesgo')
hoja_min_riesgo.write('B4', 'Pesos del Portafolio:')
for idx, (activo, peso) in enumerate(pesos_min.items()):
    hoja_min_riesgo.write(idx + 5, 2, activo)
    hoja_min_riesgo.write(idx + 5, 3, round(peso, 4))

hoja_min_riesgo.write(len(pesos_min) + 7, 2, 'Indicadores:')
for idx, row in resumen_min_df.iterrows():
    hoja_min_riesgo.write(len(pesos_min) + 8 + idx, 2, row['Indicador'])
    hoja_min_riesgo.write(len(pesos_min) + 8 + idx, 3, round(row['Valor'], 4))





# --- CIERRE ---
writer.close()
print(" El archivo se ha guardado correctamente.")

