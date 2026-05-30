"""
===================================================================================
 PROYECTO   : EcoTech Solutions S.A.
 ACTIVIDAD  : 3 - Entrega Integrada (Entrega 1 + Entrega 2 + Entrega 3)
 REQUISITO  : Sistema de Inventario + Scraping Dinámico + Enriquecimiento y Exportación
 AUTOR      : EcoTech Solutions
 FECHA      : Mayo 2026
===================================================================================
 DESCRIPCIÓN:
    Este script integra todas las entregas previas en un solo flujo.

    Entrega 1: Gestión de inventario y reportes básicos.
    Entrega 2: Scraper dinámico de MercadoLibre y análisis competitivo.
    Entrega 3: Transformación, enriquecimiento, KPIs y exportación a Power BI.
"""

import sqlite3
import time
import random
import os
import json
import warnings
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

warnings.filterwarnings('ignore')
pd.set_option('display.max_colwidth', 80)
pd.set_option('display.width', 150)
pd.set_option('display.max_rows', 200)


# ==============================================================================
# ACTIVIDAD 1: SISTEMA DE INVENTARIO - ENTREGA 1
# ==============================================================================
class EcoTechInventoryManager:
    """
    Clase que implementa el sistema de inventario de la Entrega 1.
    """
    def __init__(self, db_name="EcoTech_Inventory.db"):
        self.db_name = db_name
        self.conn = None

    def inicializar_base_datos(self):
        self.conn = sqlite3.connect(self.db_name)
        cursor = self.conn.cursor()

        cursor.execute('DROP TABLE IF EXISTS Ventas')
        cursor.execute('DROP TABLE IF EXISTS Productos')

        cursor.execute('''
        CREATE TABLE Productos (
            id_producto INT PRIMARY KEY,
            producto_nombre TEXT NOT NULL,
            categoria TEXT,
            precio_unitario DECIMAL(10,0),
            stock_actual INT,
            stock_minimo INT
        )
        ''')

        cursor.execute('''
        CREATE TABLE Ventas (
            id_venta INTEGER PRIMARY KEY AUTOINCREMENT,
            id_producto INT,
            fecha_venta DATE,
            cantidad_vendida INT,
            total_venta DECIMAL(10,0),
            FOREIGN KEY (id_producto) REFERENCES Productos (id_producto)
        )
        ''')

        productos_data = [
            (101, 'Gabinete Gamer ATX Negro', 'Gabinetes', 250000, 5, 5),
            (102, 'Tarjeta Video RTX 4060 8GB', 'Tarjetas', 2200000, 10, 3),
            (103, 'Procesador AMD Ryzen 7 5700G', 'Procesadores', 930000, 15, 5),
            (104, 'Memoria RAM DDR4 16GB 3200MHz', 'Memorias', 210000, 11, 10),
            (105, 'Disco SSD M.2 NVMe 1TB', 'Almacenamiento', 820000, 30, 10),
            (106, 'Fuente Poder 750W 80 Plus', 'Fuentes', 280000, 12, 4),
            (107, 'Motherboard B550M DDR4', 'Motherboard', 540000, 8, 3),
            (108, 'Kit Ventiladores PC 120mm RGB', 'Ventiladores', 125000, 40, 10),
            (109, 'Monitor IPS 27" 144Hz', 'Monitores', 850000, 8, 3),
            (110, 'Teclado Mecanico RGB', 'Perifericos', 180000, 25, 5)
        ]
        cursor.executemany('INSERT INTO Productos VALUES (?,?,?,?,?,?)', productos_data)

        ventas_data = [
            # Se ajustan los precios de venta para reflejar un margen de ganancia real (aprox 20-30%)
            (101, '2026-04-25', 2, 680000),   # Costo: 250k c/u -> Venta: 340k c/u
            (102, '2026-04-25', 5, 14500000), # Costo: 2.2M c/u -> Venta: 2.9M c/u
            (105, '2026-04-26', 10, 9800000), # Costo: 820k c/u -> Venta: 980k c/u
            (103, '2026-04-26', 3, 3600000),  # Costo: 930k c/u -> Venta: 1.2M c/u
            (109, '2026-04-27', 2, 2100000),  # Costo: 850k c/u -> Venta: 1.05M c/u
            (110, '2026-04-28', 5, 1250000),  # Costo: 180k c/u -> Venta: 250k c/u
            (104, '2026-04-28', 3, 840000),   # Costo: 210k c/u -> Venta: 280k c/u
            (107, '2026-04-30', 1, 720000)    # Costo: 540k c/u -> Venta: 720k c/u
        ]
        cursor.executemany('INSERT INTO Ventas (id_producto, fecha_venta, cantidad_vendida, total_venta) VALUES (?,?,?,?)', ventas_data)
        self.conn.commit()

        for venta in ventas_data:
            id_producto = venta[0]
            cantidad_vendida = venta[2]
            cursor.execute('UPDATE Productos SET stock_actual = stock_actual - ? WHERE id_producto = ?',
                           (cantidad_vendida, id_producto))
        self.conn.commit()

    @staticmethod
    def _clasificar_categoria(nombre):
        nombre = nombre.lower()
        # Unificamos criterios de búsqueda para mayor precisión en la comparativa
        if any(p in nombre for p in ['gabinete', 'chasis', 'caja', 'tower', 'crystal', 'iceberg']):
            return 'Gabinetes'
        if any(p in nombre for p in ['tarjeta', 'grafica', 'video', 'rtx', 'radeon', 'geforce', 'gtx', 'rx ']):
            return 'Tarjetas'
        if any(p in nombre for p in ['procesador', 'ryzen', 'core i', 'intel']):
            return 'Procesadores'
        if any(p in nombre for p in ['memoria ram', 'ddr4', 'ddr5', 'fury', 'sodimm', 'crucial']):
            return 'Memorias'
        if any(p in nombre for p in ['disco', 'ssd', 'nvme', 'hdd', 'unidad solida', 'unidad sólida']):
            return 'Almacenamiento'
        if any(p in nombre for p in ['fuente', 'psu', 'power']):
            return 'Fuentes'
        if any(p in nombre for p in ['board', 'motherboard', 'placa', 'prime', 'tuf', 'b550', 'b760', 'a520', 'h370', 'b450', 'b650']):
            return 'Motherboard'
        if any(p in nombre for p in ['ventilador', 'fan', 'cooler', 'pasta termica', 'pasta térmica', 'thermal']):
            return 'Ventiladores'
        if any(p in nombre for p in ['monitor']):
            return 'Monitores'
        if any(p in nombre for p in ['teclado', 'mouse', 'periferico', 'periférico']):
            return 'Perifericos'
        return 'Otros'

    def reporte_ventas_recientes(self):
        print("\n[ REPORTE DE VENTAS RECIENTES ]")
        query = '''
        SELECT V.id_venta AS ID, P.producto_nombre AS PRODUCTO, V.fecha_venta AS FECHA,
               V.cantidad_vendida AS CANT, V.total_venta AS TOTAL
        FROM Ventas V
        JOIN Productos P ON V.id_producto = P.id_producto
        ORDER BY V.fecha_venta DESC
        '''
        df = pd.read_sql_query(query, self.conn)
        print(df.to_string(index=False))

    def reporte_stock_critico(self):
        print("\n[ ALERTA: PRODUCTOS CON STOCK CRITICO ]")
        query = '''
        SELECT producto_nombre AS PRODUCTO, stock_actual AS ACTUAL, stock_minimo AS MINIMO,
               (stock_minimo - stock_actual) AS FALTANTE
        FROM Productos
        WHERE stock_actual <= stock_minimo
        '''
        df = pd.read_sql_query(query, self.conn)
        if df.empty:
            print(">> No hay productos en nivel critico.")
        else:
            print(df.to_string(index=False))

    def reporte_competencia(self):
        print("\n[ REPORTE DE PRECIOS DE COMPETENCIA ]")
        query = '''
        SELECT producto_nombre AS PRODUCTO, precio AS PRECIO
        FROM Competencia_Precios
        ORDER BY id DESC
        LIMIT 20
        '''
        df = pd.read_sql_query(query, self.conn)
        if df.empty:
            print("No hay datos de competencia disponibles.")
            return
        else:
            print(f"Total: {len(df)} productos  |  Rango: ${df['PRECIO'].min():.0f} - ${df['PRECIO'].max():.0f}  |  Promedio: ${df['PRECIO'].mean():.0f}")
            print("-" * 60)
            print(df.to_string(index=False))

        df_all = pd.read_sql_query('SELECT producto_nombre, precio FROM Competencia_Precios', self.conn)
        if len(df_all) > 0:
            print("\n[ ESTADISTICAS POR CATEGORIA ]")
            df_all['categoria'] = df_all['producto_nombre'].apply(self._clasificar_categoria)
            stats = df_all.groupby('categoria')['precio'].agg(['count', 'mean', 'median', 'min', 'max']).reset_index()
            stats.columns = ['CATEGORIA', 'PRODUCTOS', 'PROMEDIO', 'MEDIANA', 'MIN', 'MAX']
            stats['PROMEDIO'] = stats['PROMEDIO'].apply(lambda x: f'${x:,.0f}')
            stats['MEDIANA'] = stats['MEDIANA'].apply(lambda x: f'${x:,.0f}')
            stats['MIN'] = stats['MIN'].apply(lambda x: f'${x:,.0f}')
            stats['MAX'] = stats['MAX'].apply(lambda x: f'${x:,.0f}')
            print(stats.to_string(index=False))

    def reporte_comparacion_precios(self):
        print("\n[ COMPARACION PRECIOS: INVENTARIO vs MERCADO ]")
        df_inv = pd.read_sql_query('SELECT producto_nombre, categoria, precio_unitario AS precio FROM Productos', self.conn)
        df_mc = pd.read_sql_query('SELECT producto_nombre, precio FROM Competencia_Precios', self.conn)
        if df_mc.empty:
            print(">> No hay datos de competencia para comparar.")
            return None

        df_mc['categoria'] = df_mc['producto_nombre'].apply(self._clasificar_categoria)
        df_market = df_mc.groupby('categoria')['precio'].agg(['mean', 'count']).reset_index()
        df_market.columns = ['categoria', 'precio_mercado_prom', 'productos_encontrados']
        df_comp = df_inv.merge(df_market, on='categoria', how='left')

        df_comp['diferencia'] = df_comp['precio'] - df_comp['precio_mercado_prom']
        df_comp['diferencia_pct'] = ((df_comp['diferencia'] / df_comp['precio_mercado_prom'] * 100).round(1))
        df_display = df_comp[[
            'producto_nombre', 'categoria', 'precio', 'precio_mercado_prom',
            'diferencia', 'diferencia_pct', 'productos_encontrados'
        ]].copy()
        df_display.columns = [
            'PRODUCTO', 'CATEGORIA', 'PRECIO NOSOTROS',
            'PRECIO MERCADO PROM', 'DIFERENCIA', '%', 'PRODS REF'
        ]
        for col in ['PRECIO NOSOTROS', 'PRECIO MERCADO PROM']:
            df_display[col] = df_display[col].apply(lambda x: f'${x:,.0f}' if pd.notna(x) else 'N/A')
        df_display['DIFERENCIA'] = df_display['DIFERENCIA'].apply(lambda x: f'${x:+,.0f}' if pd.notna(x) else 'N/A')
        df_display['%'] = df_display['%'].apply(lambda x: f'{x:+.1f}%' if pd.notna(x) else 'N/A')
        print(df_display.to_string(index=False))
        return df_comp

    def generar_grafico_comparativo(self, df_comparacion):
        if df_comparacion is None or df_comparacion.empty:
            return
        try:
            import matplotlib.pyplot as plt
            df = df_comparacion.dropna(subset=['precio_mercado_prom']).copy()
            if df.empty:
                return
            fig, ax = plt.subplots(figsize=(10, 5))
            y_pos = range(len(df))
            bars1 = ax.barh([x + 0.2 for x in y_pos], df['precio'], height=0.4,
                            label='Nuestro Precio', color='#2E86AB')
            bars2 = ax.barh([x - 0.2 for x in y_pos], df['precio_mercado_prom'],
                            height=0.4, label='Precio Mercado Prom', color='#A23B72')
            for bar in bars1:
                ax.text(bar.get_width() + max(df['precio'].max(), df['precio_mercado_prom'].max()) * 0.01,
                        bar.get_y() + bar.get_height() / 2,
                        f'${bar.get_width():,.0f}',
                        va='center', fontsize=7, color='#2E86AB')
            for bar in bars2:
                ax.text(bar.get_width() + max(df['precio'].max(), df['precio_mercado_prom'].max()) * 0.01,
                        bar.get_y() + bar.get_height() / 2,
                        f'${bar.get_width():,.0f}',
                        va='center', fontsize=7, color='#A23B72')
            ax.set_yticks(y_pos)
            ax.set_yticklabels(df['producto_nombre'], fontsize=8)
            ax.set_xlabel('Precio (COP)')
            ax.set_title('Comparación de Precios: Inventario vs Mercado')
            ax.legend()
            ax.set_xlim(0, max(df['precio'].max(), df['precio_mercado_prom'].max()) * 1.25)
            plt.tight_layout()
            os.makedirs('exports', exist_ok=True)
            plt.savefig('exports/comparativa_precios.png', dpi=150)
            print(f"\n[ GRAFICO ] Comparativa guardada en exports/comparativa_precios.png")
            plt.close()
        except ImportError:
            print("  matplotlib no disponible")

    def cerrar_conexion(self):
        if self.conn:
            self.conn.close()


# ==============================================================================
# ACTIVIDAD 2: SCRAPING DINÁMICO Y ANÁLISIS DE COMPETENCIA - ENTREGA 2
# ==============================================================================
class EcoTechMarketAnalyzer:
    """
    [REQUISITO ACTIVIDAD 3: SCRAPER FUNCIONAL]
    Esta clase implementa el scraper dinámico utilizando Selenium (para ejecución JS) 
    y BeautifulSoup (para parseo de HTML), cumpliendo con la extracción de 
    información relevante de MercadoLibre.
    """
    def __init__(self, db_name="EcoTech_Inventory.db", max_paginas=3):
        # Se utiliza la URL que funcionaba en la Entrega 2 para evitar errores 404
        # Se añade _DisplayType_LF (Lista) y _NoIndex_True para mayor estabilidad y menor carga de trackers
        self.url_base = "https://listado.mercadolibre.com.co/componentes-pc_DisplayType_LF_NoIndex_True"
        self.db_name = db_name
        self.max_paginas = max_paginas
        self.driver = self._configurar_driver()
        self._inicializar_tabla_competencia()

    def _configurar_driver(self):
        chrome_options = Options()
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        chrome_options.add_argument("--disable-blink-features=AutomationControlled")
        chrome_options.add_argument(f"--window-size={random.choice(['1920,1080', '1366,768', '1536,864', '1440,900'])}")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--lang=es-CO")
        chrome_options.add_argument("--disable-extensions")
        chrome_options.add_argument("--incognito")
        user_agents = [
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
            "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:132.0) Gecko/20100101 Firefox/132.0",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10.15; rv:132.0) Gecko/20100101 Firefox/132.0",
            "Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:132.0) Gecko/20100101 Firefox/132.0"
        ]
        chrome_options.add_argument(f"user-agent={random.choice(user_agents)}")
        chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        chrome_options.add_experimental_option("useAutomationExtension", False)
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)
        stealth_script = """
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
        Object.defineProperty(navigator, 'languages', {get: () => ['es-CO', 'es', 'en']});
        Object.defineProperty(navigator, 'hardwareConcurrency', {get: () => 8});
        Object.defineProperty(navigator, 'deviceMemory', {get: () => 8});
        const originalQuery = window.navigator.permissions.query;
        window.navigator.permissions.query = (parameters) => (
            parameters.name === 'notifications' ?
            Promise.resolve({state: Notification.permission}) :
            originalQuery(parameters)
        );
        window.chrome = {
            runtime: {}, loadTimes: function() {}, csi: function() {}, app: {}
        };
        Object.defineProperty(navigator, 'connection', {
            get: () => ({effectiveType: '4g', rtt: 100, downlink: 10})
        });
        // Engañar huella de WebGL
        const getParameter = WebGLRenderingContext.prototype.getParameter;
        WebGLRenderingContext.prototype.getParameter = function(p) {
            // Simular hardware común para evitar fingerprinting de GPU
            if (p === 37445) return 'Google Inc. (NVIDIA)';
            if (p === 37446) return 'ANGLE (NVIDIA, NVIDIA GeForce RTX 3060 Laptop GPU Direct3D11 vs_5_0 ps_5_0, D3D11)';
            return getParameter(p);
        };
        // Engañar huella de Canvas
        const originalGetImageData = CanvasRenderingContext2D.prototype.getImageData;
        CanvasRenderingContext2D.prototype.getImageData = function(x, y, w, h) {
            const res = originalGetImageData.apply(this, arguments);
            res.data[0] = res.data[0] + (Math.random() > 0.5 ? 1 : -1);
            return res;
        };
        """
        driver.execute_cdp_cmd("Network.setExtraHTTPHeaders", {
            "headers": {
                "Accept-Language": "es-CO,es;q=0.9,en;q=0.8",
                "Referer": "https://www.google.com/"
            }
        })
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source": stealth_script})
        return driver

    def _inicializar_tabla_competencia(self):
        with sqlite3.connect(self.db_name) as conn:
            cursor = conn.cursor()
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS Competencia_Precios (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    producto_nombre TEXT,
                    precio REAL,
                    enlace_web TEXT,
                    fecha_consulta TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.commit()

    def _scroll_humano(self):
        try:
            altura_total = self.driver.execute_script("return document.body.scrollHeight")
            pasos = random.randint(5, 10)
            for i in range(pasos):
                destino = int((altura_total / pasos) * (i + 1) * random.uniform(0.8, 1.0))
                self.driver.execute_script(f"window.scrollTo({{top: {destino}, behavior: 'smooth'}});")
                time.sleep(random.uniform(0.8, 2.0))
        except WebDriverException:
            pass

    def _extraer_productos_pagina(self):
        productos = []
        try:
            WebDriverWait(self.driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, ".ui-search-layout, .ui-search-results, .poly-card, .ui-search-item__title"))
            )
        except TimeoutException:
            return productos
        
        if "Hubo un error" in self.driver.page_source or "ui-empty-state" in self.driver.page_source:
            print("  !! Mercado Libre detectó la automatización o la URL es inaccesible.")
            return productos

        time.sleep(random.uniform(2, 3))
        soup = BeautifulSoup(self.driver.page_source, "lxml")
        
        # Búsqueda más amplia de selectores para capturar productos de diferentes layouts
        articulos = soup.select('li.ui-search-layout__item, .poly-card, .ui-search-result__wrapper')

        for item in articulos:
            try:
                # Intentar múltiples selectores de título
                nombre_elem = item.select_one('.poly-component__title, .ui-search-item__title, h2, .ui-search-item__group--title h2')
                
                if not nombre_elem:
                    continue
                nombre = nombre_elem.get_text(strip=True)
                
                precio_elem = item.select_one('.andes-money-amount__fraction')
                if not precio_elem:
                    continue
                precio_texto = precio_elem.get_text(strip=True)
                precio = float(precio_texto.replace('.', '').replace(',', ''))
                link = nombre_elem.get('href', '') if nombre_elem.name == 'a' else item.find('a', href=True).get('href', '')
                if link and not link.startswith('http'):
                    link = 'https://www.mercadolibre.com.co' + link
                productos.append({
                    "nombre": nombre,
                    "precio": precio,
                    "link": link
                })
            except (AttributeError, ValueError, TypeError):
                continue

        return productos

    def _guardar_datos(self, nombre, precio, link):
        # [REQUISITO ACTIVIDAD 3: INGESTA EN BASE DE DATOS]
        try:
            with sqlite3.connect(self.db_name) as conn:
                cursor = conn.cursor()
                cursor.execute('''
                    INSERT INTO Competencia_Precios
                    (producto_nombre, precio, enlace_web)
                    VALUES (?, ?, ?)
                ''', (nombre, precio, link))
                conn.commit()
        except sqlite3.Error:
            pass

    def _ir_siguiente_pagina(self):
        try:
            soup = BeautifulSoup(self.driver.page_source, "lxml")
            next_btn = soup.find("a", string="Siguiente")
            if not next_btn:
                next_btn = soup.select_one("a[title='Siguiente']")
            if not next_btn:
                pagination = soup.find("li", class_="andes-pagination__button--next")
                if pagination:
                    next_btn = pagination.find("a")
            if next_btn and next_btn.get('href'):
                next_url = next_btn['href']
                if not next_url.startswith('http'):
                    next_url = 'https://listado.mercadolibre.com.co' + next_url
                self.driver.get(next_url)
                time.sleep(random.uniform(3, 5))
                return True
            return False
        except Exception:
            return False

    def ejecutar_scraping(self, guardar_html_debug=True):
        pagina_actual = 1
        todos_los_datos = []
        url_actual = self.url_base
        total_acumulado = 0

        print("\n" + "="*60)
        print("  INICIANDO SCRAPER DINÁMICO (Selenium + BeautifulSoup)")
        print("  Extrayendo precios de la competencia para análisis comparativo...")
        print("="*60)

        # PASO CRÍTICO: Entrar primero a la Home para generar cookies y sesión orgánica
        try:
            print("  [Step 0] Iniciando navegación orgánica para evitar bloqueos...")
            self.driver.get("https://www.mercadolibre.com.co/")
            time.sleep(random.uniform(5, 8))
        except Exception:
            pass

        while pagina_actual <= self.max_paginas:
            try:
                self.driver.get(url_actual)
                # Espera aleatoria dinámica para simular lectura de página
                time.sleep(random.uniform(7, 12))
                
                self._scroll_humano()
                time.sleep(random.uniform(2, 4))

                # Verificación proactiva de bloqueo y reintento con refresh
                if "Hubo un error" in self.driver.page_source or "ui-empty-state" in self.driver.page_source:
                    print(f"  !! Posible bloqueo en página {pagina_actual}. Reintentando refresco...")
                    self.driver.delete_all_cookies() # Limpiar rastro
                    time.sleep(random.uniform(2, 4))
                    self.driver.refresh()
                    time.sleep(random.uniform(10, 15))
                    self._scroll_humano()

                if "Hubo un error" in self.driver.page_source or "ui-empty-state" in self.driver.page_source:
                    print(f"  !! Mercado Libre bloqueó la solicitud en página {pagina_actual}.")
                    if pagina_actual == 1 and total_acumulado == 0: break
                    else: pagina_actual += 1; continue

                if guardar_html_debug:
                    with open("debug.html", "w", encoding='utf-8') as f:
                        f.write(self.driver.page_source)

                productos = self._extraer_productos_pagina()
                total_acumulado += len(productos)
                print(f"  Pagina {pagina_actual}: {len(productos)} productos  ({total_acumulado} acumulados)")

                if not productos and pagina_actual == 1:
                    print("  !! No se encontraron productos. Revise debug.html")
                    break

                for prod in productos:
                    self._guardar_datos(prod["nombre"], prod["precio"], prod["link"])
                    todos_los_datos.append({
                        "Producto": prod["nombre"],
                        "Precio Market": prod["precio"]
                    })

                if pagina_actual < self.max_paginas:
                    if not self._ir_siguiente_pagina():
                        break

                pagina_actual += 1
            except (WebDriverException, TimeoutException) as e:
                print(f"  ! Error en pagina {pagina_actual}: {e}")
                time.sleep(5)
                pagina_actual += 1
                continue

        return pd.DataFrame(todos_los_datos)

    def cerrar(self):
        try:
            self.driver.quit()
        except WebDriverException:
            pass


# ==============================================================================
# ACTIVIDAD 3: TRANSFORMACIÓN, ENRIQUECIMIENTO Y EXPORTACIÓN - ENTREGA 3
# ==============================================================================
class DataEnrichment:
    """
    SISTEMA DE ENRIQUECIMIENTO - ACTIVIDAD 3
    [REQUISITO ACTIVIDAD 3: TRANSFORMACIÓN Y ENRIQUECIMIENTO]
    Esta clase toma los datos brutos (internos y scrapeados) y aplica lógica de 
    negocio para generar nuevas métricas (ABC, Stock Crítico, Márgenes) 
    mejorando la calidad del análisis.
    """
    def __init__(self, db_name="EcoTech_Inventory.db"):
        self.db_name = db_name
        self.conn = sqlite3.connect(db_name)
        self.conn.row_factory = sqlite3.Row
        self.cursor = self.conn.cursor()
        self.crear_tablas_adicionales()

    def crear_tablas_adicionales(self):
        """[ACTIVIDAD 3] [OBSERVACIÓN PROFESORA]: Ampliación del modelo de datos 
        para incluir entidades de Clientes, Proveedores, Categorías y Auditoría."""
        try:
            self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS Categorias (
                id_categoria INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre_categoria TEXT UNIQUE NOT NULL,
                descripcion TEXT,
                margen_esperado DECIMAL(5,2)
            )
            ''')
            self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS Clientes (
                id_cliente INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre_cliente TEXT NOT NULL,
                tipo_cliente TEXT CHECK(tipo_cliente IN ('Mayorista', 'Minorista', 'Consumidor')),
                email TEXT,
                telefono TEXT,
                ciudad TEXT,
                fecha_registro DATE
            )
            ''')
            self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS Proveedores (
                id_proveedor INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre_proveedor TEXT NOT NULL,
                contacto TEXT,
                email TEXT,
                telefono TEXT,
                pais_origen TEXT,
                tiempo_entrega_dias INTEGER,
                calidad_rating DECIMAL(3,2)
            )
            ''')
            self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS DetalleVentas (
                id_detalle INTEGER PRIMARY KEY AUTOINCREMENT,
                id_venta INTEGER,
                id_producto INTEGER,
                cantidad_vendida INT,
                precio_unitario_venta DECIMAL(12,0),
                subtotal DECIMAL(12,0),
                descuento DECIMAL(5,2),
                total_linea DECIMAL(12,0),
                FOREIGN KEY (id_venta) REFERENCES Ventas (id_venta),
                FOREIGN KEY (id_producto) REFERENCES Productos (id_producto)
            )
            ''')
            self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS Auditoria (
                id_auditoria INTEGER PRIMARY KEY AUTOINCREMENT,
                tabla_afectada TEXT,
                tipo_operacion TEXT CHECK(tipo_operacion IN ('INSERT', 'UPDATE', 'DELETE')),
                id_registro INTEGER,
                cambios_realizados TEXT,
                fecha_cambio TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                usuario TEXT
            )
            ''')
            self.conn.commit()
            
            self.cursor.execute('SELECT COUNT(*) FROM Categorias')
            if self.cursor.fetchone()[0] == 0:
                self._cargar_datos_adicionales()
            self._generar_detalle_ventas_automatico()
        except sqlite3.Error as e:
            print(f"Error al crear tablas adicionales: {e}")

    def _cargar_datos_adicionales(self):
        categorias_data = [
            (1, 'Gabinetes', 'Cajas y chasis para PC', 35.0),
            (2, 'Tarjetas', 'Tarjetas gráficas y aceleradoras', 45.0),
            (3, 'Procesadores', 'CPUs y procesadores', 40.0),
            (4, 'Memorias', 'RAM y almacenamiento interno', 38.0),
            (5, 'Almacenamiento', 'SSDs, HDDs y NVMe', 42.0),
            (6, 'Fuentes', 'Fuentes de poder certificadas', 32.0),
            (7, 'Motherboard', 'Placas base y chipsets', 38.0),
            (8, 'Ventiladores', 'Sistemas de refrigeración', 30.0),
            (9, 'Monitores', 'Pantallas y displays', 25.0),
            (10, 'Perifericos', 'Teclados, mouses y accesorios', 20.0),
        ]
        self.cursor.executemany('INSERT OR IGNORE INTO Categorias VALUES (?,?,?,?)', categorias_data)

        clientes_data = [
            (1, 'TechStore Colombia', 'Mayorista', 'info@techstore.co', '601234567', 'Bogotá', '2024-01-15'),
            (2, 'PC Gaming Pro', 'Minorista', 'ventas@pcgaming.co', '602345678', 'Medellín', '2024-02-20'),
            (3, 'Juan Pérez', 'Consumidor', 'juan@email.com', '3001234567', 'Cali', '2024-03-10'),
            (4, 'María García', 'Consumidor', 'maria@email.com', '3002345678', 'Barranquilla', '2024-03-15'),
            (5, 'SysTech Ltda', 'Mayorista', 'contacto@systech.co', '603456789', 'Cartagena', '2024-04-01'),
        ]
        self.cursor.executemany('INSERT OR IGNORE INTO Clientes VALUES (?,?,?,?,?,?,?)', clientes_data)

        proveedores_data = [
            (1, 'ASUS Global', 'John Smith', 'sales@asus.com', '+86-2-5179-0858', 'Taiwan', 14, 4.85),
            (2, 'AMD Latam', 'Carlos López', 'sales.latam@amd.com', '+55-11-98765432', 'Brasil', 21, 4.90),
            (3, 'Kingston Memory', 'Sandra Miller', 'sales@kingston.com', '+1-714-435-2600', 'USA', 10, 4.75),
            (4, 'Corsair Components', 'Mike Johnson', 'sales@corsair.com', '+1-510-657-8747', 'USA', 12, 4.80),
            (5, 'Seagate Storage', 'David Chen', 'sales@seagate.com', '+1-408-658-1891', 'USA', 15, 4.70),
        ]
        self.cursor.executemany('INSERT OR IGNORE INTO Proveedores VALUES (?,?,?,?,?,?,?,?)', proveedores_data)
        self.conn.commit()
        print("✓ Tablas adicionales cargadas exitosamente en la BD")

    def _generar_detalle_ventas_automatico(self):
        self.cursor.execute('SELECT COUNT(*) FROM DetalleVentas')
        if self.cursor.fetchone()[0] > 0:
            return
            
        self.cursor.execute('SELECT id_venta, id_producto, cantidad_vendida, total_venta FROM Ventas')
        ventas = self.cursor.fetchall()
        
        detalles = []
        for v in ventas:
            precio_u = v['total_venta'] / v['cantidad_vendida']
            detalles.append((
                v['id_venta'], v['id_producto'], v['cantidad_vendida'], 
                precio_u, v['total_venta'], 0, v['total_venta']
            ))
        
        self.cursor.executemany('''
            INSERT INTO DetalleVentas (id_venta, id_producto, cantidad_vendida, 
            precio_unitario_venta, subtotal, descuento, total_linea)
            VALUES (?,?,?,?,?,?,?)
        ''', detalles)
        self.conn.commit()
        self._registrar_auditoria('DetalleVentas', 'INSERT', len(detalles), 'Generación automática de líneas de detalle')

    def _registrar_auditoria(self, tabla, operacion, registro_id, cambios):
        try:
            self.cursor.execute('''
                INSERT INTO Auditoria (tabla_afectada, tipo_operacion, id_registro, cambios_realizados, usuario)
                VALUES (?, ?, ?, ?, ?)
            ''', (tabla, operacion, registro_id, cambios, 'Sistema_EcoTech_Auto'))
            self.conn.commit()
        except:
            pass

    def enriquecer_productos(self):
        print("\n" + "="*60)
        print("[ A3: TRANSFORMACIÓN Y ENRIQUECIMIENTO DE PRODUCTOS ]")
        print("="*60)

        query_productos = 'SELECT id_producto, producto_nombre, categoria, precio_unitario, stock_actual, stock_minimo FROM Productos'
        df_prod = pd.read_sql_query(query_productos, self.conn)
        df_prod['valor_inventario'] = df_prod['precio_unitario'] * df_prod['stock_actual']
        df_prod_sorted = df_prod.sort_values('valor_inventario', ascending=False)
        cumsum = df_prod_sorted['valor_inventario'].cumsum()
        total = cumsum.iloc[-1] if len(cumsum) > 0 else 1

        def clasificar_abc(valor):
            pct = (valor / total) * 100
            if pct <= 80: return 'A - Alto valor'
            elif pct <= 95: return 'B - Medio valor'
            else: return 'C - Bajo valor'

        df_prod_sorted['clasificacion_abc'] = df_prod_sorted['valor_inventario'].cumsum().apply(clasificar_abc)
        df_prod = df_prod_sorted.sort_values('id_producto').reset_index(drop=True)

        def estado_stock(actual, minimo):
            if actual <= minimo: return 'CRÍTICO'
            elif actual <= minimo * 2: return 'BAJO'
            elif actual >= minimo * 4: return 'ALTO'
            else: return 'NORMAL'

        df_prod['estado_stock'] = df_prod.apply(lambda x: estado_stock(x['stock_actual'], x['stock_minimo']), axis=1)
        df_prod['dias_para_agotar'] = df_prod.apply(lambda x: round((x['stock_actual'] * 30) / 100) if x['stock_actual'] > 0 else 0, axis=1)

        print(f"✓ Se enriquecieron {len(df_prod)} productos")
        print(df_prod[['producto_nombre', 'categoria', 'precio_unitario', 'clasificacion_abc', 'estado_stock']].to_string(index=False))
        return df_prod

    def enriquecer_ventas(self):
        print("\n" + "="*60)
        print("[ A3: ENRIQUECIMIENTO DE VENTAS - MÁRGENES ]")
        print("="*60)
        query_ventas = '''
        SELECT V.id_venta, V.id_producto, P.producto_nombre, P.categoria, P.precio_unitario,
               V.fecha_venta, V.cantidad_vendida, V.total_venta
        FROM Ventas V
        JOIN Productos P ON V.id_producto = P.id_producto
        ORDER BY V.fecha_venta DESC
        '''
        df_ventas = pd.read_sql_query(query_ventas, self.conn)
        df_ventas['fecha_venta'] = pd.to_datetime(df_ventas['fecha_venta'])
        hoy = datetime.now()
        df_ventas['dias_desde_venta'] = (hoy - df_ventas['fecha_venta']).dt.days
        df_ventas['precio_venta_unitario'] = (df_ventas['total_venta'] / df_ventas['cantidad_vendida']).round(0)
        margen_unitario = df_ventas['precio_venta_unitario'] - df_ventas['precio_unitario']
        df_ventas['margen_total'] = (margen_unitario * df_ventas['cantidad_vendida']).round(0)
        df_ventas['margen_pct'] = ((margen_unitario / df_ventas['precio_unitario']) * 100).round(2)

        def clasificar_venta(margen_pct):
            if margen_pct >= 50: return 'Excelente'
            elif margen_pct >= 25: return 'Buena'
            elif margen_pct >= 0: return 'Normal'
            else: return 'Bajo margen'

        df_ventas['calidad_venta'] = df_ventas['margen_pct'].apply(clasificar_venta)
        print(f"✓ Se enriquecieron {len(df_ventas)} registros de ventas")
        print(df_ventas[['producto_nombre', 'cantidad_vendida', 'total_venta', 'margen_pct', 'calidad_venta']].to_string(index=False))
        self._registrar_auditoria('Ventas', 'UPDATE', len(df_ventas), 'Cálculo de márgenes y calidad de venta')
        return df_ventas

    def analizar_competitividad(self):
        print("\n" + "="*60)
        print("[ A3: ANÁLISIS COMPETITIVO (INTERNO VS MERCADO) ]")
        print("="*60)
        query_internos = 'SELECT categoria, AVG(precio_unitario) as precio_promedio_interno, COUNT(*) as productos_internos FROM Productos GROUP BY categoria'
        df_internos = pd.read_sql_query(query_internos, self.conn)
        df_comp = pd.read_sql_query('SELECT producto_nombre, precio FROM Competencia_Precios', self.conn)
        
        if df_comp.empty:
            print("⚠ No hay datos de competencia disponibles")
            return None
            
        df_comp['categoria'] = df_comp['producto_nombre'].apply(self._clasificar_categoria)
        df_mercado = df_comp.groupby('categoria')['precio'].agg([
            ('precio_promedio_mercado', 'mean'),
            ('precio_min_mercado', 'min'),
            ('precio_max_mercado', 'max'),
            ('productos_encontrados', 'count')
        ]).reset_index()
        
        df_posicion = df_internos.merge(df_mercado, on='categoria', how='left')
        df_posicion['diferencia'] = df_posicion['precio_promedio_interno'] - df_posicion['precio_promedio_mercado']
        df_posicion['diferencia_pct'] = (df_posicion['diferencia'] / df_posicion['precio_promedio_mercado'] * 100).round(2)

        def posicion_competitiva(pct):
            if pd.isna(pct): return 'Sin Datos'
            if pct < -10: return 'Muy Competitivo'
            elif pct < 0: return 'Competitivo'
            elif pct < 15: return 'Neutral'
            else: return 'Caro'

        df_posicion['posicion'] = df_posicion['diferencia_pct'].apply(posicion_competitiva)
        
        df_print = df_posicion.copy()
        for col in ['precio_promedio_interno', 'precio_promedio_mercado']:
            df_print[col] = df_print[col].apply(lambda x: f"${x:,.0f}" if pd.notna(x) else "N/A")
        df_print['diferencia_pct'] = df_print['diferencia_pct'].apply(lambda x: f"{x:+.2f}%" if pd.notna(x) else "N/A")

        print(df_print[['categoria', 'precio_promedio_interno', 'precio_promedio_mercado', 'diferencia_pct', 'posicion']].to_string(index=False))
        return df_posicion

    @staticmethod
    def _clasificar_categoria(nombre):
        nombre = nombre.lower()
        categorias_map = {
            'Gabinetes': ['gabinete', 'chasis', 'caja', 'mid tower', 'crystal'],
            'Tarjetas': ['tarjeta', 'grafica', 'video', 'rtx', 'radeon', 'geforce', 'gtx'],
            'Procesadores': ['procesador', 'ryzen', 'core i'],
            'Memorias': ['memoria ram', 'ddr4', 'ddr5', 'fury', 'sodimm'],
            'Almacenamiento': ['disco', 'ssd', 'nvme', 'hdd'],
            'Fuentes': ['fuente', 'psu', 'power'],
            'Motherboard': ['board', 'motherboard', 'placa', 'prime', 'tuf'],
            'Ventiladores': ['ventilador', 'fan', 'cooler'],
            'Monitores': ['monitor', 'pantalla'],
            'Perifericos': ['teclado', 'mouse', 'periferico']
        }
        for cat, keywords in categorias_map.items():
            if any(kw in nombre for kw in keywords): return cat
        return 'Otros'

    def generar_indicadores_kpi(self, df_ventas):
        print("\n[ INDICADORES CLAVE DE DESEMPEÑO (KPIs) ]")
        kpis = {
            'Total de Ventas': df_ventas['total_venta'].sum(),
            'Cantidad de Transacciones': len(df_ventas),
            'Ticket Promedio': df_ventas['total_venta'].mean(),
            'Margen Total (COP)': df_ventas['margen_total'].sum(),
            'Margen Promedio (%)': df_ventas['margen_pct'].mean(),
            'Producto Más Vendido': df_ventas.groupby('producto_nombre')['cantidad_vendida'].sum().idxmax() if not df_ventas.empty else "N/A",
            'Categoría Más Lucrativa': df_ventas.groupby('categoria')['margen_total'].sum().idxmax() if not df_ventas.empty else "N/A",
        }
        for key, val in kpis.items():
            if 'COP' in key or 'Total' in key or 'Margen T' in key or 'Ticket' in key:
                print(f"  {key:.<40} ${val:,.0f}")
            elif '%' in key:
                print(f"  {key:.<40} {val:.2f}%")
            else:
                print(f"  {key:.<40} {val}")
        return kpis

    def exportar_excel_powerbi(self, df_prod, df_ventas, df_posicion):
        print("\n" + "="*60)
        print("[ A3: CONEXIÓN Y PREPARACIÓN PARA POWER BI ]")
        print("="*60)
        archivo_excel = "EcoTech_Datos_Enriquecidos.xlsx"
        try:
            with pd.ExcelWriter(archivo_excel, engine='openpyxl') as writer:
                df_prod.to_excel(writer, sheet_name='Productos', index=False)
                
                df_ventas_export = df_ventas.copy()
                df_ventas_export['fecha_venta'] = df_ventas_export['fecha_venta'].dt.date
                df_ventas_export.to_excel(writer, sheet_name='Ventas', index=False)
                
                if df_posicion is not None:
                    df_posicion.to_excel(writer, sheet_name='Competitividad', index=False)
                
                # Resúmenes listos para KPIs rápidos
                resumen_categoria = df_ventas.groupby('categoria').agg({
                    'total_venta': 'sum',
                    'cantidad_vendida': 'sum',
                    'margen_total': 'sum',
                    'margen_pct': 'mean',
                    'id_venta': 'count'
                }).reset_index()
                resumen_categoria.columns = ['Categoria', 'Ingresos', 'Unidades', 'Margen Total', 'Margen %', 'Transacciones']
                resumen_categoria.to_excel(writer, sheet_name='Resumen_Categoria', index=False)
                
                # Matriz de Stock por Categoría y Estado (Requerido para visualización)
                matriz_stock = df_prod.groupby(['categoria', 'estado_stock']).size().unstack(fill_value=0)
                matriz_stock.to_excel(writer, sheet_name='Matriz_Stock')

                # Nuevas entidades relacionales requeridas
                # REQUISITO: Incluir producto_nombre en Detalle_Ventas para Power BI
                query_dv = '''
                    SELECT DV.*, P.producto_nombre 
                    FROM DetalleVentas DV 
                    JOIN Productos P ON DV.id_producto = P.id_producto
                '''
                pd.read_sql_query(query_dv, self.conn).to_excel(writer, sheet_name='Detalle_Ventas', index=False)
                pd.read_sql_query('SELECT * FROM Proveedores', self.conn).to_excel(writer, sheet_name='Proveedores', index=False)
                pd.read_sql_query('SELECT * FROM Clientes', self.conn).to_excel(writer, sheet_name='Clientes', index=False)
                pd.read_sql_query('SELECT * FROM Categorias', self.conn).to_excel(writer, sheet_name='Maestro_Categorias', index=False)
                pd.read_sql_query('SELECT * FROM Auditoria ORDER BY fecha_cambio DESC', self.conn).to_excel(writer, sheet_name='Log_Auditoria', index=False)
                
            self._aplicar_estilos_excel(archivo_excel)
            print(f"✓ Archivo multi-hoja exportado exitosamente: {archivo_excel}")
            return archivo_excel
        except Exception as e:
            print(f"✗ Error al exportar Excel: {e}")
            return None

    @staticmethod
    def _aplicar_estilos_excel(archivo):
        try:
            from openpyxl import load_workbook
            wb = load_workbook(archivo)
            for ws in wb.sheetnames:
                sheet = wb[ws]
                header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True)
                for row in sheet.iter_rows(min_row=1, max_row=1):
                    for cell in row:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
            wb.save(archivo)
        except:
            pass

    def cerrar(self):
        self.conn.close()

# ==============================================================================
# ORQUESTACIÓN PRINCIPAL DEL SISTEMA (código integrado)
# ==============================================================================
def implementar_solucion():
    # Limpiar consola para mejor visibilidad de evidencias
    if os.name == 'nt': os.system('cls')
    else: os.system('clear')
    
    print("=" * 80)
    print("   ECOTECH SOLUTIONS S.A. - SISTEMA INTEGRADO DE ANALÍTICA (ENTREGA 3)")
    print("   Estudiantes: Jorge, Lina y Justin")
    print("=" * 80)
    print("\n" + "=" * 80)
    print("   ENTREGA 3: TRANSFORMACIÓN, ENRIQUECIMIENTO Y ANÁLISIS DE DATOS")
    print("   Solución: EcoTech Solutions S.A.")
    print("   Fecha: " + datetime.now().strftime("%d de %B de %Y"))
    print("=" * 80)

    db_name = "EcoTech_Inventory.db"
    inventory = None
    analyzer = None
    enrichment = None

    try:
        print("\n" + "=" * 60)
        print("   [ACTIVIDAD 1] ENTREGA 1: SISTEMA DE INVENTARIO")
        print("=" * 60)
        inventory = EcoTechInventoryManager(db_name)
        inventory.inicializar_base_datos()

        print("\n" + "=" * 60)
        print("   [ACTIVIDAD 2] ENTREGA 2: SCRAPING DE COMPETENCIA")
        print("=" * 60)
        analyzer = EcoTechMarketAnalyzer(db_name=db_name, max_paginas=3)
        df_resultados = analyzer.ejecutar_scraping(guardar_html_debug=True)
        if not df_resultados.empty:
            print("\n[ VISTA PREVIA - PRODUCTOS CAPTURADOS ]")
            print("-" * 56)
            print(df_resultados.to_string(index=False))
            print("-" * 56)
            print(f"   Total: {len(df_resultados)} productos capturados")
        else:
            print("\n   No se pudieron capturar productos. Revise debug.html")

        print("\n" + "=" * 60)
        print("   [ENTREGA 1+2] REPORTES DE INVENTARIO Y COMPETENCIA")
        print("=" * 60)
        inventory.reporte_ventas_recientes()
        inventory.reporte_stock_critico()
        inventory.reporte_competencia()
        df_comparacion = inventory.reporte_comparacion_precios()
        inventory.generar_grafico_comparativo(df_comparacion)

        print("\n" + "=" * 60)
        print("   [ACTIVIDAD 3] ENTREGA 3: ENRIQUECIMIENTO Y ANALÍTICA AVANZADA")
        print("=" * 60)
        enrichment = DataEnrichment(db_name)
        df_productos_enriquecidos = enrichment.enriquecer_productos()
        df_ventas_enriquecidas = enrichment.enriquecer_ventas()
        df_posicion_competitiva = enrichment.analizar_competitividad()
        kpis = enrichment.generar_indicadores_kpi(df_ventas_enriquecidas)

        # PASO FINAL: CONEXIÓN CON POWER BI
        archivo_excel = enrichment.exportar_excel_powerbi(
            df_productos_enriquecidos,
            df_ventas_enriquecidas,
            df_posicion_competitiva
        )
        
    except Exception as e:
        print(f"\nERROR EN EL PIPELINE: {e}")
    finally:
        if analyzer:
            analyzer.cerrar()
        if inventory:
            inventory.cerrar_conexion()
        if enrichment:
            enrichment.cerrar()
        print("\n" + "=" * 80)
        print("   FIN DEL PROCESO - DATOS LISTOS PARA CARGAR EN POWER BI")
        print("=" * 80)


# ==============================================================================
# PUNTO DE ENTRADA
# ==============================================================================
if __name__ == "__main__":
    implementar_solucion()
