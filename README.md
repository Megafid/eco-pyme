# 🌿 ECO PYME

Aplicación web para **cuantificar y gestionar la huella de carbono e hídrica de PYMES**.
Construida con Python, Streamlit, Pandas, NumPy, Plotly, ReportLab y openpyxl.

Metodologías de referencia: **GHG Protocol**, **ISO 14064-1**, **IPCC**, **Water Footprint Network** e **ISO 14046**.

> ⚠️ **Los datos no son permanentes.** Se guardan en `st.session_state` (sesión del navegador) y se pierden al recargar o cerrar la página.
> Exporte un respaldo JSON o Excel desde **Datos y calidad** y vuelva a importarlo cuando lo necesite.

> ⚠️ **Los factores incluidos son DEMOSTRATIVOS** (valores de referencia no oficiales). Antes de reportar,
> reemplácelos por factores oficiales vigentes en la pestaña **Factores**, indique fuente y año, y cambie el tipo a «Oficial».
> La app muestra advertencias mientras se usen factores demostrativos.

## Contenido del repositorio

```
app.py            # aplicación completa
requirements.txt  # dependencias
README.md         # este archivo
```

## Funcionalidades

| Módulo | Qué hace |
|---|---|
| Perfil empresarial | Empresa, actividad, ubicación, trabajadores, instalaciones y procesos |
| Huella de carbono | Alcances 1, 2 y categorías 3.1, 3.4, 3.5, 3.6, 3.7 y 3.9. `Emisiones = Actividad × Factor`, con conversión de unidades (solo entre unidades de la misma dimensión) y resultado en kg y t CO₂e |
| Huella hídrica | Flujos de agua, balance hídrico, consumo neto, huella azul y gris (`HH gris = L / (Cmax − Cnat)`), calidad de efluentes (pH, DBO5, DQO, SST, aceites y grasas, etc.) y agua virtual de insumos |
| Factores | Biblioteca editable (valor, unidad, año, región, fuente) diferenciando **Oficial** y **Demostrativo** |
| Dashboard | Indicadores, tablas y gráficos interactivos por periodo, proceso, fuente y alcance, con trazabilidad actividad → factor → resultado |
| Estadística | Media, mediana, mínimo, máximo, varianza, desviación estándar y coeficiente de variación |
| Simulador | Escenarios de ahorro eléctrico, combustibles, sustitución de combustible, refrigerantes y agua, sobre copias de los resultados (no modifica datos reales) |
| Plan de mejora | Medidas, objetivos, indicadores, responsables, presupuesto, plazos y avance |
| Informes | PDF y Excel con datos de la empresa, metodología, factores, cálculos, resultados, gráficos y conclusiones |
| Datos y calidad | Respaldo/importación JSON y Excel, detección de duplicados, faltantes, unidades inválidas, balance descuadrado y pruebas de cálculo integradas |

## Criterios de cálculo

- **Calidad del dato**: cada registro es *Medido*, *Estimado*, *Cero* o *No disponible*. «No disponible» se excluye del cálculo y se informa; nunca se trata como cero.
- **Balance hídrico**: `Extracción = Descarga + Incorporado al producto + Evaporación y pérdidas + ΔAlmacenamiento + Residuo`. El residuo se muestra explícitamente.
- **Agua reutilizada**: se registra aparte (reutilización interna) y **no** se suma a la extracción, para evitar doble conteo.
- **Huella azul**: agua incorporada al producto + evaporación y pérdidas. **Consumo neto**: extracción − descarga.
- **Huella gris**: `L = (Cefl − Cent) × V`; `HH gris = L / (Cmax − Cnat)`. Se calcula por parámetro y el parámetro crítico (el mayor) define la huella gris de cada proceso y periodo. Se valida `Cmax > Cnat` y las unidades de concentración y volumen. pH y temperatura se registran pero no son cargas másicas. El volumen descargado **no** es la huella gris.
- **Simulador**: la equivalencia entre combustibles la define el usuario (no se inventa); los supuestos del modelo de agua se muestran junto a los resultados.

## Instalación y ejecución local

Requiere Python 3.10 o superior.

```bash
python -m venv .venv
source .venv/bin/activate        # En Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

La aplicación se abre en `http://localhost:8501` con una **empresa ficticia de procesamiento de alimentos** y datos sintéticos de demostración.
Para empezar con su empresa: **Datos y calidad → Restablecer → Vaciar datos** (o edite el perfil y cargue sus registros).

## Publicación en GitHub + Streamlit Community Cloud

1. Cree un repositorio en GitHub (por ejemplo `eco-pyme`) y suba los tres archivos en la raíz:
   ```bash
   git init
   git add app.py requirements.txt README.md
   git commit -m "ECO PYME: versión inicial"
   git branch -M main
   git remote add origin https://github.com/<usuario>/eco-pyme.git
   git push -u origin main
   ```
2. Ingrese a <https://share.streamlit.io> e inicie sesión con GitHub.
3. Pulse **Create app** → **Deploy a public app from GitHub**.
4. Seleccione el repositorio, la rama `main` y como **Main file path** escriba `app.py`.
5. Pulse **Deploy**. Streamlit Community Cloud instalará `requirements.txt` automáticamente.

Cada `git push` a la rama actualiza la aplicación publicada.

## Verificación

En **Datos y calidad → Verificación de cálculos** se ejecutan pruebas internas: conversiones de unidades, emisión
(actividad × factor), exclusión de datos no disponibles, huella gris (con conversión de unidades), balance hídrico
(sin doble conteo de reutilización) y estadística descriptiva.

## Limitaciones

- Sin base de datos, autenticación ni IA (previstos para una siguiente fase). La persistencia depende de los respaldos.
- Se usa un único factor en CO₂e por actividad: el desglose por gas (CO₂, CH₄, N₂O) y la elección del PCG deben reflejarse en la fuente del factor.
- Alcance 2 con método basado en ubicación únicamente.
- La huella hídrica verde no se calcula.
- Los coeficientes de agua virtual son ilustrativos; no los use para reportar sin reemplazarlos por fuentes verificables.
