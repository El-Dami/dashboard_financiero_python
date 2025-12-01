import yfinance as yf
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
from datetime import datetime
from google.colab import files
from tqdm.notebook import tqdm

# --- CONFIGURACIÓN DE RUTA Y NOMBRE DEL ARCHIVO EN GOOGLE COLAB ---
carpeta_salida = "/content"  # Google Colab guarda archivos en esta ruta temporal
archivo_excel = os.path.join(carpeta_salida, "resumen_acciones.xlsx")


# --- FUNCIONES DE ANÁLISIS ---
def asegurar_hoja(writer, nombre):
    if nombre[:31] not in writer.sheets:
        worksheet = writer.book.add_worksheet(nombre[:31])
        writer.sheets[nombre[:31]] = worksheet
    return writer.sheets[nombre[:31]]


def calcular_estadisticas(hoja):
    return pd.DataFrame(
        {
            "Media": hoja.mean(),
            "Mediana": hoja.median(),
            "Desvío Estándar": hoja.std(),
            "Percentil 25": hoja.quantile(0.25),
            "Percentil 75": hoja.quantile(0.75),
            "Coef. de Variación": hoja.std() / hoja.mean(),
        }
    ).T


def graficar_individuales(hoja, ticker, nombre_hoja, carpeta_salida, writer):
    fig, ax = plt.subplots(figsize=(8, 4))
    hoja["Retorno Acumulado"].plot(ax=ax, title=f"Retorno Acumulado - {nombre_hoja}")
    ax.set_xlabel("Fecha")
    ax.set_ylabel("Retorno acumulado")
    plt.tight_layout()
    fig_path_acum = os.path.join(carpeta_salida, f"{ticker}_retorno_acumulado.png")
    plt.savefig(fig_path_acum)
    plt.close()

    fig, ax = plt.subplots(figsize=(8, 4))
    hoja["Retorno Diario"].plot(
        ax=ax, title=f"Retorno Diario - {nombre_hoja}", color="orange"
    )
    ax.set_xlabel("Fecha")
    ax.set_ylabel("Retorno diario")
    promedio = hoja["Retorno Diario"].mean().item()
    plt.axhline(promedio, color="gray", linestyle="--", label="Promedio")
    plt.legend()
    plt.tight_layout()
    fig_path_diario = os.path.join(carpeta_salida, f"{ticker}_retorno_diario.png")
    plt.savefig(fig_path_diario)
    plt.close()

    worksheet = asegurar_hoja(writer, nombre_hoja)
    worksheet.insert_image("J2", fig_path_acum)
    worksheet.insert_image("J20", fig_path_diario)


# --- INICIO DEL ANÁLISIS COMPLETO ---
cedears_growth = ["AAPL.BA", "AMZN.BA", "TSLA.BA"]
cedears_value = ["KO.BA", "JNJ.BA", "PG.BA"]
etf = ["SPY.BA"]
tickers = cedears_growth + cedears_value + etf

categorias = {t: "Growth" for t in cedears_growth}
categorias.update({t: "Value" for t in cedears_value})
categorias.update({t: "ETF" for t in etf})

fecha_fin = datetime.now().strftime("%Y-%m-%d")
fecha_inicio = (datetime.now() - pd.DateOffset(years=3)).strftime(
    "%Y-%m-%d"
)  # Últimos 3 años

precios = pd.DataFrame()
resultados = {}
resumen = pd.DataFrame()

writer = pd.ExcelWriter(archivo_excel, engine="xlsxwriter")

# --- Barra de Progreso ---
with tqdm(total=len(tickers), desc="Análisis de CEDEARs", unit="ticker") as pbar:
    for ticker in tickers:
        try:
            df = yf.download(ticker, start=fecha_inicio, end=fecha_fin)[["Close"]]
            if df.empty:
                print(f"Sin datos: {ticker}")
                continue
            df = df.rename(columns={"Close": ticker})
            precios = pd.concat([precios, df], axis=1)

            retornos = df.pct_change()
            ret_acum = (1 + retornos).cumprod() - 1
            volatilidad = retornos.rolling(window=20).std() * (
                252**0.5
            )  # Anualización de la volatilidad

            hoja = pd.concat(
                [
                    df,
                    retornos.rename(columns={ticker: "Retorno Diario"}),
                    ret_acum.rename(columns={ticker: "Retorno Acumulado"}),
                    volatilidad.rename(columns={ticker: "Volatilidad"}),
                ],
                axis=1,
            )

            hoja.to_excel(writer, sheet_name=ticker[:31])
            stats = calcular_estadisticas(hoja)
            stats.to_excel(writer, sheet_name=ticker[:31], startrow=len(hoja) + 3)

            graficar_individuales(hoja, ticker, ticker, carpeta_salida, writer)

            resultados[ticker] = {
                "Retorno Total (%)": round(ret_acum.iloc[-1].item() * 100, 2),
                "Volatilidad Anual (%)": round(volatilidad.mean().item() * 100, 2),
            }
            pbar.update(1)  # Actualiza la barra de progreso por cada ticker
        except Exception as e:
            print(f"Error con {ticker}: {e}")

# Crear hoja resumen
resumen = pd.DataFrame(resultados).T
resumen["Categoría"] = resumen.index.map(lambda x: categorias.get(x, "Sin Categoría"))
resumen.to_excel(writer, sheet_name="Resumen")

# --- CÁLCULO DE LA FRONTERA EFICIENTE ---

# Calcular rendimientos esperados (diarios)
rendimientos_esperados = precios.pct_change().mean()

# Asegurarse de que los rendimientos esperados tengan las mismas dimensiones
rendimientos_esperados = rendimientos_esperados[
    : len(tickers)
]  # Asegurar que coincidan con los tickers

# Calcular la matriz de varianza-covarianza
matriz_covarianza = precios.pct_change().cov()

# Número de activos
num_activos = len(tickers)

# Simulación de 10,000 portafolios aleatorios
np.random.seed(42)
portafolios = []
for _ in range(10000):
    pesos = np.random.random(num_activos)
    pesos /= np.sum(pesos)

    # Rendimiento esperado del portafolio
    rendimiento_portafolio = np.sum(pesos * rendimientos_esperados)

    # Riesgo (volatilidad) del portafolio
    riesgo_portafolio = np.sqrt(np.dot(pesos.T, np.dot(matriz_covarianza, pesos)))

    portafolios.append([rendimiento_portafolio, riesgo_portafolio, pesos])

# Convertir la lista de portafolios en un DataFrame
portafolios_df = pd.DataFrame(portafolios, columns=["Rendimiento", "Riesgo", "Pesos"])

# --- Graficar la frontera eficiente con las carteras clásicas ---
fig, ax = plt.subplots(figsize=(12, 6))

# Graficar la frontera eficiente
ax.scatter(
    portafolios_df["Riesgo"],
    portafolios_df["Rendimiento"],
    c=portafolios_df["Rendimiento"] / portafolios_df["Riesgo"],
    cmap="viridis",
)
ax.set_xlabel("Riesgo (Volatilidad Anual)")  # Eje X: Volatilidad anual
ax.set_ylabel("Rendimiento Esperado Anual (%)")  # Eje Y: Rendimiento esperado anual
ax.set_title("Frontera Eficiente")

# Encontrar la cartera de máximo rendimiento y mínimo riesgo
cartera_max_rendimiento = portafolios_df.iloc[portafolios_df["Rendimiento"].idxmax()]
cartera_min_riesgo = portafolios_df.iloc[portafolios_df["Riesgo"].idxmin()]

# Graficar las carteras clásicas
ax.scatter(
    cartera_max_rendimiento["Riesgo"],
    cartera_max_rendimiento["Rendimiento"],
    marker="*",
    color="red",
    s=200,
    label="Máximo Rendimiento",
)
ax.scatter(
    cartera_min_riesgo["Riesgo"],
    cartera_min_riesgo["Rendimiento"],
    marker="*",
    color="blue",
    s=200,
    label="Mínimo Riesgo",
)

ax.legend()
plt.tight_layout()

# Guardar el gráfico de la frontera eficiente
fig_path = os.path.join(carpeta_salida, "frontera_eficiente.png")
plt.savefig(fig_path)
plt.close()

hoja_comp = asegurar_hoja(writer, "Resumen")
hoja_comp.insert_image("J2", fig_path)

# --- MOSTRAR LA MATRIZ DE VARIANZA-COVARIANZA Y LOS PESOS ---
# Insertamos la matriz de varianza-covarianza debajo del gráfico
matriz_cov_path = os.path.join(carpeta_salida, "matriz_covarianza.png")
fig, ax = plt.subplots(figsize=(12, 6))
ax.imshow(matriz_covarianza, cmap="coolwarm", interpolation="none")
ax.set_title("Matriz de Covarianza de los Activos")
plt.colorbar(ax.imshow(matriz_covarianza, cmap="coolwarm", interpolation="none"))
plt.tight_layout()
plt.savefig(matriz_cov_path)
plt.close()

hoja_comp.insert_image("J30", matriz_cov_path)

# Insertamos los pesos de cada portafolio debajo del gráfico de la frontera eficiente
# Para graficar los pesos de cada portafolio, tenemos que separar la columna de "Pesos"
pesos_df = pd.DataFrame(
    portafolios_df["Pesos"].tolist(),
    columns=[f"Activo {i+1}" for i in range(num_activos)],
)

# Graficar los pesos de cada portafolio
pesos_path = os.path.join(carpeta_salida, "pesos_portafolios.png")
fig, ax = plt.subplots(figsize=(12, 6))
pesos_df.plot(ax=ax, legend=False)
ax.set_title("Pesos de los Activos en los Portafolios")
plt.tight_layout()
plt.savefig(pesos_path)
plt.close()

hoja_comp.insert_image("J58", pesos_path)

# --- DESCARGAR EL ARCHIVO FINAL ---
writer.close()
files.download(archivo_excel)
print(f"El archivo se ha guardado correctamente.")
