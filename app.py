from flask import Flask, render_template_string, request, jsonify, send_file
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
import os
import time
import json
import threading
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import platform
from PIL import Image
import io
import pyautogui

def configurar_chrome_para_render():
    options = Options()
    
    if platform.system() == "Linux":
        options.add_argument('--headless')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-gpu')
        options.add_argument('--disable-extensions')
        options.add_argument('--disable-plugins')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/139.0.0.0 Safari/537.36')
        options.add_experimental_option('useAutomationExtension', False)
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.binary_location = "/usr/bin/google-chrome"
    else:
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-gpu')
        options.add_argument('--window-size=1920,1080')
    
    return options

app = Flask(__name__)

progreso_actual = {
    'estado': 'idle',
    'mensaje': 'Listo para iniciar',
    'placa_actual': '',
    'total': 0,
    'procesadas': 0,
    'porcentaje': 0,
    'resultados': [],
    'archivo_excel': '',
    'inicio_proceso': None
}

TIMEOUT_PROCESO = 900

def limpiar_proceso_si_colgado():
    global progreso_actual
    
    if (progreso_actual['estado'] == 'processing' and 
        progreso_actual['inicio_proceso'] and
        datetime.now() - progreso_actual['inicio_proceso'] > timedelta(seconds=TIMEOUT_PROCESO)):
        
        progreso_actual.update({
            'estado': 'idle',
            'mensaje': 'Proceso anterior cancelado por timeout',
            'placa_actual': '',
            'total': 0,
            'procesadas': 0,
            'porcentaje': 0,
            'resultados': [],
            'archivo_excel': '',
            'inicio_proceso': None
        })

class SimitScraper:
    def __init__(self):
        self.resultados = []
        self.driver = None
        self.proceso_cancelado = False
    
    def actualizar_progreso(self, mensaje, placa_actual='', total=0, procesadas=0):
        global progreso_actual
        
        if self.proceso_cancelado:
            return
        
        porcentaje = 0
        if total > 0:
            porcentaje = round((procesadas / total) * 100, 1)
            porcentaje = min(porcentaje, 100)
        
        progreso_actual.update({
            'mensaje': mensaje,
            'placa_actual': placa_actual,
            'total': total,
            'procesadas': procesadas,
            'porcentaje': porcentaje
        })

    def llegar_a_simit_definitivo(self, driver):
        urls_simit = [
            "https://www.fcm.org.co/simit/#/home-public",
            "https://www.fcm.org.co/simit/",
            "https://fcm.org.co/simit/#/home-public"
        ]
        
        for intento in range(len(urls_simit)):
            url = urls_simit[intento]
            
            try:
                driver.get(url)
                time.sleep(10)
                
                page_title = driver.title.lower()
                page_source = driver.page_source.lower()
                current_url = driver.current_url.lower()
                
                if any(indicador in page_title or indicador in current_url or indicador in page_source 
                       for indicador in ['simit', 'fcm', 'multas', 'infracciones']):
                    
                    campo_encontrado = False
                    selectores = [
                        "#txtBusqueda",
                        "input[id='txtBusqueda']",
                        "input[placeholder*='placa']",
                        "input[placeholder*='cédula']",
                        "input[placeholder*='documento']",
                        "input[type='text']",
                        "input[name*='buscar']",
                        "input[id*='buscar']",
                        "input[class*='form-control']"
                    ]
                    
                    for selector in selectores:
                        try:
                            campos = driver.find_elements(By.CSS_SELECTOR, selector)
                            for campo in campos:
                                if campo.is_displayed() and campo.is_enabled():
                                    driver.execute_script("arguments[0].scrollIntoView(true);", campo)
                                    time.sleep(2)
                                    
                                    try:
                                        campo.click()
                                        time.sleep(1)
                                    except:
                                        try:
                                            driver.execute_script("arguments[0].focus();", campo)
                                            time.sleep(1)
                                        except:
                                            pass
                                    
                                    try:
                                        campo.clear()
                                        campo.send_keys("TEST")
                                        campo.clear()
                                        campo_encontrado = True
                                        break
                                    except Exception as e:
                                        pass
                                        
                            if campo_encontrado:
                                break
                                
                        except:
                            continue
                    
                    if campo_encontrado:
                        return True
                    else:
                        try:
                            driver.execute_script("window.scrollTo(0, 0);")
                            time.sleep(2)
                            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                            time.sleep(2)
                            driver.execute_script("window.scrollTo(0, 0);")
                            time.sleep(3)
                            
                            for selector in selectores:
                                try:
                                    campo = driver.find_element(By.CSS_SELECTOR, selector)
                                    if campo.is_displayed():
                                        campo.click()
                                        time.sleep(1)
                                        campo.send_keys("TEST")
                                        campo.clear()
                                        return True
                                except:
                                    continue
                        except:
                            pass
                
            except Exception as e:
                pass
            
            if intento < len(urls_simit) - 1:
                time.sleep(5)
        
        return False

    def buscar_placa_robusta(self, driver, placa):
        selectores = [
            "#txtBusqueda",
            "input[id='txtBusqueda']",
            "input[type='text']",
            "input[class*='form-control']"
        ]
        
        for selector in selectores:
            try:
                campos = driver.find_elements(By.CSS_SELECTOR, selector)
                for campo in campos:
                    if campo.is_displayed() and campo.is_enabled():
                        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", campo)
                        time.sleep(1)
                        campo.click()
                        time.sleep(1)
                        
                        campo.clear()
                        time.sleep(0.5)
                        campo.send_keys(placa)
                        time.sleep(1)
                        
                        try:
                            campo.send_keys("\n")
                        except:
                            try:
                                botones = driver.find_elements(By.XPATH, "//button[contains(@class, 'btn') or contains(text(), 'Buscar') or contains(text(), 'buscar')]")
                                for boton in botones:
                                    if boton.is_displayed():
                                        boton.click()
                                        break
                            except:
                                driver.execute_script("arguments[0].form.submit();", campo)
                        
                        return True
                        
            except Exception as e:
                continue
        
        return False

    def detectar_multas_precisa(self, driver, placa):
        """
        FUNCIÓN CORREGIDA - Detecta correctamente si hay multas
        """
        try:
            time.sleep(6)
            
            try:
                tabla = driver.find_element(By.ID, "multaTable")
                
                tbody = tabla.find_element(By.TAG_NAME, "tbody")
                filas = tbody.find_elements(By.TAG_NAME, "tr")
                
                filas_validas = 0
                for fila in filas:
                    try:
                        celdas = fila.find_elements(By.TAG_NAME, "td")
                        if len(celdas) >= 5:  
                            texto_fila = fila.text.strip()
                            if (texto_fila and 
                                len(texto_fila) > 10 and
                                'no se encontr' not in texto_fila.lower() and
                                'sin multa' not in texto_fila.lower() and
                                'sin comparendo' not in texto_fila.lower()):
                                filas_validas += 1
                    except:
                        continue
                
                print(f"DEBUG: Filas válidas encontradas: {filas_validas}")
                
                if filas_validas > 0:
                    return True, filas_validas
                else:
                    return False, 0
                    
            except Exception as e:
                print(f"DEBUG: No se encontró tabla multaTable - {str(e)}")
            
            texto_pagina = driver.page_source.lower()
            
            mensajes_sin_multas = [
                "no se encontraron comparendos",
                "no se encontraron multas",
                "no tiene multas",
                "sin comparendos",
                "sin multas registradas",
                "0 comparendos",
                "no hay infracciones",
                "no se encontraron registros",
                "no tiene comparendos",
                "no posee comparendos"
            ]
            
            for mensaje in mensajes_sin_multas:
                if mensaje in texto_pagina:
                    print(f"DEBUG: Encontrado mensaje sin multas: {mensaje}")
                    return False, 0
            
            if 'table' in texto_pagina and 'comparendo' in texto_pagina:
                print("DEBUG: Hay indicios de multas pero no se pudo procesar la tabla")
                return True, 1
            
            return False, 0
            
        except Exception as e:
            print(f"ERROR en detectar_multas_precisa: {str(e)}")
            return False, 0

    def extraer_datos_tabla_html(self, driver, placa):
        """
        FUNCIÓN CORREGIDA - Extrae datos según la estructura REAL del HTML
        """
        datos_multas = []
        
        try:
            tabla = driver.find_element(By.ID, "multaTable")
            tbody = tabla.find_element(By.TAG_NAME, "tbody")
            filas = tbody.find_elements(By.TAG_NAME, "tr")
            
            print(f"DEBUG: Procesando {len(filas)} filas de la tabla")
            
            for idx, fila in enumerate(filas):
                try:
                    celdas = fila.find_elements(By.TAG_NAME, "td")
                    
                    if len(celdas) < 5:
                        continue
                    
                    multa = {}
                    
                    try:
                        celda_tipo = celdas[0]
                        try:
                            link = celda_tipo.find_element(By.CSS_SELECTOR, "a span.insuit-u, a")
                            numero_comparendo = link.text.strip()
                        except:
                            numero_comparendo = celda_tipo.text.strip().split('\n')[0]
                        
                        multa['Número'] = numero_comparendo
                        
                        try:
                            tipo_p = celda_tipo.find_element(By.CSS_SELECTOR, "p")
                            multa['Tipo'] = tipo_p.text.strip()
                        except:
                            multa['Tipo'] = "Multa"
                        
                        try:
                            fecha_span = celda_tipo.find_element(By.CSS_SELECTOR, "span.fs-13")
                            fecha_texto = fecha_span.text.strip()
                            if ':' in fecha_texto:
                                fecha = fecha_texto.split(':')[1].strip()
                            else:
                                fecha = fecha_texto
                            multa['Fecha'] = fecha
                        except:
                            multa['Fecha'] = ""
                        
                    except Exception as e:
                        print(f"ERROR en columna Tipo: {str(e)}")
                        multa['Número'] = ""
                        multa['Tipo'] = "Multa"
                        multa['Fecha'] = ""
                    
                    try:
                        multa['Notificación'] = celdas[1].text.strip()
                    except:
                        multa['Notificación'] = ""
                    
                    try:
                        multa['Placa'] = celdas[2].text.strip()
                    except:
                        multa['Placa'] = placa
                    
                    try:
                        multa['Secretaría'] = celdas[3].text.strip()
                    except:
                        multa['Secretaría'] = ""
                    
                    try:
                        celda_infraccion = celdas[4]
                        
                        try:
                            codigo_span = celda_infraccion.find_element(By.CSS_SELECTOR, "label span")
                            codigo = codigo_span.text.strip()
                        except:
                            codigo = celda_infraccion.text.strip().split('\n')[0]
                        
                        try:
                            popover = celda_infraccion.find_element(By.CSS_SELECTOR, "span[data-content]")
                            descripcion = popover.get_attribute("data-content")
                            multa['Infracción'] = f"{codigo} - {descripcion}"
                        except:
                            multa['Infracción'] = codigo
                            
                    except:
                        multa['Infracción'] = ""
                    
                    try:
                        multa['Estado'] = celdas[5].text.strip()
                    except:
                        multa['Estado'] = ""
                    
                    try:
                        celda_valor = celdas[6]
                        texto_valor = celda_valor.text.strip()
                        lineas = texto_valor.split('\n')
                        
                        multa['Valor'] = lineas[0].strip() if len(lineas) > 0 else ""
                        
                        if len(lineas) > 1 and 'interés' in lineas[1].lower():
                            multa['Interés'] = lineas[1].replace('Interés', '').strip()
                        else:
                            multa['Interés'] = ""
                    except:
                        multa['Valor'] = ""
                        multa['Interés'] = ""
                    
                    try:
                        celda_total = celdas[7]
                        texto_total = celda_total.text.strip()
                        multa['Total a Pagar'] = texto_total.split('\n')[0].strip()
                    except:
                        multa['Total a Pagar'] = ""
                    
                    if multa.get('Número') or multa.get('Placa'):
                        datos_multas.append(multa)
                        print(f"DEBUG: Multa extraída - Número: {multa.get('Número')}, Placa: {multa.get('Placa')}")
                    
                except Exception as e:
                    print(f"ERROR procesando fila {idx}: {str(e)}")
                    continue
            
            print(f"DEBUG: Total de multas extraídas: {len(datos_multas)}")
            return datos_multas
            
        except Exception as e:
            print(f"ERROR en extraer_datos_tabla_html: {str(e)}")
            return []

    def tomar_captura_pantalla_completa(self, placa, driver):
        try:
            if not os.path.exists("capturas"):
                os.makedirs("capturas")
            
            timestamp = datetime.now().strftime('%H%M%S')
            screenshot_path = f"capturas/{placa}_{timestamp}.png"
            
            try:
                screenshot = pyautogui.screenshot()
                screenshot.save(screenshot_path)
                
                if os.path.exists(screenshot_path) and os.path.getsize(screenshot_path) > 1000:
                    return screenshot_path
                    
            except Exception as e:
                driver.execute_script("window.scrollTo(0, 0);")
                time.sleep(1)
                driver.save_screenshot(screenshot_path)
                
                if os.path.exists(screenshot_path) and os.path.getsize(screenshot_path) > 1000:
                    return screenshot_path
            
            return "Sin captura"
                
        except Exception as e:
            return "Sin captura"

    def buscar_placas(self, placas):
        global progreso_actual
        
        try:
            progreso_actual['estado'] = 'processing'
            progreso_actual['inicio_proceso'] = datetime.now()
            
            self.actualizar_progreso("Iniciando proceso...", total=len(placas), procesadas=0)
            
            service = Service()
            options = configurar_chrome_para_render()
            
            self.actualizar_progreso("Iniciando navegador...", total=len(placas), procesadas=0)
            
            try:
                self.driver = webdriver.Chrome(service=service, options=options)
                self.driver.set_page_load_timeout(40)
                self.driver.implicitly_wait(10)
            except Exception as e:
                raise Exception(f"Error iniciando Chrome: {str(e)}")
            
            self.actualizar_progreso("Navegando a SIMIT...", total=len(placas), procesadas=0)
            
            simit_funcional = self.llegar_a_simit_definitivo(self.driver)
            if not simit_funcional:
                pass
            
            for idx, placa in enumerate(placas):
                if self.proceso_cancelado:
                    break
                    
                try:
                    self.actualizar_progreso(f"Procesando: {placa}", placa, len(placas), idx)
                    
                    if self.buscar_placa_robusta(self.driver, placa):
                        time.sleep(8)
                        
                        tiene_multas, num_multas = self.detectar_multas_precisa(self.driver, placa)
                        
                        print(f"DEBUG: Placa {placa} - Tiene multas: {tiene_multas}, Número: {num_multas}")
                        
                        datos_multas = []
                        if tiene_multas:
                            self.actualizar_progreso(f"Extrayendo datos de {placa}...", placa, len(placas), idx)
                            datos_multas = self.extraer_datos_tabla_html(self.driver, placa)
                            print(f"DEBUG: Datos extraídos para {placa}: {len(datos_multas)} multas")
                        
                        self.actualizar_progreso(f"Capturando pantalla de {placa}...", placa, len(placas), idx)
                        screenshot_path = self.tomar_captura_pantalla_completa(placa, self.driver)
                        
                        estado_multas = "Sí" if tiene_multas else "No"
                        self.resultados.append((placa, estado_multas, "Éxito", screenshot_path, datos_multas))
                        
                    else:
                        screenshot_path = self.tomar_captura_pantalla_completa(placa, self.driver)
                        self.resultados.append((placa, "Error", "No se pudo buscar", screenshot_path, []))
                    
                    procesadas_actual = idx + 1
                    self.actualizar_progreso(f"Completada: {placa}", placa, len(placas), procesadas_actual)
                    
                except Exception as e:
                    print(f"ERROR procesando placa {placa}: {str(e)}")
                    procesadas_actual = idx + 1
                    self.actualizar_progreso(f"Error en {placa}", placa, len(placas), procesadas_actual)
                    screenshot_path = self.tomar_captura_pantalla_completa(placa, self.driver)
                    self.resultados.append((placa, "Error", "Error técnico", screenshot_path, []))
            
            if not self.proceso_cancelado:
                self.actualizar_progreso("Generando Excel...", total=len(placas), procesadas=len(placas))
                archivo_excel = self.guardar_resultados_en_excel()
                
                if archivo_excel and os.path.exists(archivo_excel):
                    progreso_actual.update({
                        'estado': 'completed',
                        'resultados': self.resultados,
                        'archivo_excel': archivo_excel,
                        'porcentaje': 100,
                        'procesadas': len(placas),
                        'total': len(placas),
                        'mensaje': 'Proceso completado. Excel listo para descarga.'
                    })
                else:
                    raise Exception("Error generando Excel")
            
        except Exception as e:
            print(f"ERROR GENERAL: {str(e)}")
            if not self.proceso_cancelado:
                progreso_actual.update({
                    'estado': 'error',
                    'mensaje': f"Error: {str(e)}",
                    'porcentaje': 0
                })
        finally:
            try:
                if self.driver:
                    self.driver.quit()
            except:
                pass

    def guardar_resultados_en_excel(self):
        try:
            if not os.path.exists("reportes_excel"):
                os.makedirs("reportes_excel")
                
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            archivo = f"reportes_excel/reporte_simit_{timestamp}.xlsx"
            
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "Resumen Visual"

            verde_oscuro = "1F7246"
            verde_claro = "C6E0B4"
            rojo_claro = "FFE6E6"
            
            ws1.column_dimensions['A'].width = 15
            ws1.column_dimensions['B'].width = 15
            ws1.column_dimensions['C'].width = 15
            ws1.column_dimensions['D'].width = 70

            ws1.merge_cells('A1:D2')
            titulo = ws1.cell(row=1, column=1, value="FORMATO DE CONTROL DE MULTAS DE TRÁNSITO")
            titulo.font = Font(name='Arial', size=16, bold=True, color="FFFFFF")
            titulo.alignment = Alignment(horizontal="center", vertical="center")
            titulo.fill = PatternFill(start_color=verde_oscuro, end_color=verde_oscuro, fill_type="solid")

            ws1.merge_cells('A3:D3')
            fecha = ws1.cell(row=3, column=1, value=f"Reporte generado el: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
            fecha.font = Font(name='Arial', size=10, italic=True)
            fecha.alignment = Alignment(horizontal="right")

            encabezados = ["Placa", "¿Tiene Multas?", "Resultado", "Evidencia"]
            for col, encabezado in enumerate(encabezados, 1):
                celda = ws1.cell(row=4, column=col, value=encabezado)
                celda.font = Font(name='Arial', size=11, bold=True, color="FFFFFF")
                celda.fill = PatternFill(start_color=verde_oscuro, end_color=verde_oscuro, fill_type="solid")
                celda.alignment = Alignment(horizontal="center", vertical="center")

            current_row = 5
            for placa, tiene_multa, resultado, captura, datos_multas in self.resultados:
                fill_color = verde_claro if resultado == "Éxito" and tiene_multa == "No" else rojo_claro if tiene_multa == "Sí" else "FFCCCC"
                
                ws1.cell(row=current_row, column=1, value=placa).fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
                celda_multa = ws1.cell(row=current_row, column=2, value=tiene_multa)
                celda_multa.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
                if tiene_multa == "Sí":
                    celda_multa.font = Font(color="FF0000", bold=True)
                ws1.cell(row=current_row, column=3, value=resultado).fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
                ws1.cell(row=current_row, column=4, value="Ver imagen adjunta").fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
                
                if captura != "Sin captura" and os.path.exists(captura):
                    try:
                        img = ExcelImage(captura)
                        img.width = 500
                        img.height = 250
                        ws1.row_dimensions[current_row].height = 190
                        ws1.add_image(img, f"D{current_row}")
                    except Exception as e:
                        pass
                
                current_row += 1

            ws2 = wb.create_sheet(title="Datos Detallados")
            
            ws2.column_dimensions['A'].width = 15
            ws2.column_dimensions['B'].width = 20
            ws2.column_dimensions['C'].width = 15
            ws2.column_dimensions['D'].width = 25
            ws2.column_dimensions['E'].width = 50
            ws2.column_dimensions['F'].width = 20
            ws2.column_dimensions['G'].width = 15
            ws2.column_dimensions['H'].width = 15
            ws2.column_dimensions['I'].width = 20
            ws2.column_dimensions['J'].width = 15

            ws2.merge_cells('A1:J2')
            titulo2 = ws2.cell(row=1, column=1, value="DATOS DETALLADOS DE MULTAS")
            titulo2.font = Font(name='Arial', size=16, bold=True, color="FFFFFF")
            titulo2.alignment = Alignment(horizontal="center", vertical="center")
            titulo2.fill = PatternFill(start_color=verde_oscuro, end_color=verde_oscuro, fill_type="solid")

            encabezados2 = ["Placa", "N° Comparendo", "Tipo", "Secretaría", "Infracción", "Estado", "Valor", "Interés", "Total a Pagar", "Fecha"]
            for col, encabezado in enumerate(encabezados2, 1):
                celda = ws2.cell(row=3, column=col, value=encabezado)
                celda.font = Font(name='Arial', size=11, bold=True, color="FFFFFF")
                celda.fill = PatternFill(start_color=verde_oscuro, end_color=verde_oscuro, fill_type="solid")
                celda.alignment = Alignment(horizontal="center", vertical="center")

            current_row2 = 4
            total_multas_escritas = 0
            
            for placa, tiene_multa, resultado, captura, datos_multas in self.resultados:
                if datos_multas and len(datos_multas) > 0:
                    print(f"DEBUG EXCEL: Escribiendo {len(datos_multas)} multas para placa {placa}")
                    
                    for multa in datos_multas:
                        ws2.cell(row=current_row2, column=1, value=multa.get('Placa', placa))
                        ws2.cell(row=current_row2, column=2, value=multa.get('Número', ''))
                        ws2.cell(row=current_row2, column=3, value=multa.get('Tipo', ''))
                        ws2.cell(row=current_row2, column=4, value=multa.get('Secretaría', ''))
                        
                        infraccion_cell = ws2.cell(row=current_row2, column=5, value=multa.get('Infracción', ''))
                        infraccion_cell.alignment = Alignment(wrap_text=True, vertical="top")
                        
                        ws2.cell(row=current_row2, column=6, value=multa.get('Estado', ''))
                        ws2.cell(row=current_row2, column=7, value=multa.get('Valor', ''))
                        ws2.cell(row=current_row2, column=8, value=multa.get('Interés', ''))
                        ws2.cell(row=current_row2, column=9, value=multa.get('Total a Pagar', ''))
                        ws2.cell(row=current_row2, column=10, value=multa.get('Fecha', ''))
                        
                        current_row2 += 1
                        total_multas_escritas += 1
            
            print(f"DEBUG EXCEL: Total de multas escritas en Excel: {total_multas_escritas}")

            wb.save(archivo)
            
            if os.path.exists(archivo) and os.path.getsize(archivo) > 1000:
                print(f"DEBUG EXCEL: Archivo guardado exitosamente: {archivo}")
                return archivo
            else:
                print("ERROR EXCEL: Archivo no se guardó correctamente")
                return None
            
        except Exception as e:
            print(f"ERROR en guardar_resultados_en_excel: {str(e)}")
            return None

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/iniciar_proceso', methods=['POST'])
def iniciar_proceso():
    global progreso_actual
    
    try:
        limpiar_proceso_si_colgado()
        
        data = request.get_json()
        placas_texto = data.get('placas', '')
        aceptacion_datos = data.get('aceptacion_datos', False)
        
        if not aceptacion_datos:
            return jsonify({'error': 'Debe aceptar el tratamiento de datos personales para continuar'}), 400
        
        placas = [placa.strip().upper() for placa in placas_texto.split('\n') if placa.strip()]
        
        if not placas:
            return jsonify({'error': 'No se ingresaron placas válidas'}), 400
        
        if progreso_actual['estado'] == 'processing':
            return jsonify({'error': 'Ya hay un proceso en ejecución. Espere unos minutos.'}), 400
        
        progreso_actual = {
            'estado': 'idle',
            'mensaje': 'Iniciando...',
            'placa_actual': '',
            'total': len(placas),
            'procesadas': 0,
            'porcentaje': 0,
            'resultados': [],
            'archivo_excel': '',
            'inicio_proceso': datetime.now()
        }
        
        scraper = SimitScraper()
        thread = threading.Thread(target=scraper.buscar_placas, args=(placas,))
        thread.daemon = True
        thread.start()
        
        return jsonify({'success': True, 'mensaje': 'Proceso iniciado', 'total_placas': len(placas)})
        
    except Exception as e:
        return jsonify({'error': f'Error: {str(e)}'}), 500

@app.route('/progreso')
def obtener_progreso():
    global progreso_actual
    limpiar_proceso_si_colgado()
    return jsonify(progreso_actual.copy())

@app.route('/descargar_excel')
def descargar_excel():
    global progreso_actual
    
    archivo_excel = progreso_actual.get('archivo_excel', '')
    
    if archivo_excel and os.path.exists(archivo_excel):
        try:
            return send_file(
                archivo_excel, 
                as_attachment=True,
                download_name=f"reporte_simit_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
        except Exception as e:
            return jsonify({'error': f'Error enviando archivo: {str(e)}'}), 500
    else:
        return jsonify({'error': 'No hay archivo disponible'}), 404

HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>SIMIT Scraper</title>
    <style>
        * { 
            margin: 0; 
            padding: 0; 
            box-sizing: border-box; 
        }
        
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Inter', 'Segoe UI', sans-serif;
            background: #f8f9fa;
            color: #2d3748;
            line-height: 1.6;
        }
        
        .sidebar {
            position: fixed;
            left: 0;
            top: 0;
            width: 260px;
            height: 100vh;
            background: white;
            border-right: 1px solid #e5e7eb;
            padding: 32px 24px;
            display: flex;
            flex-direction: column;
        }
        
        .logo-section {
            display: flex;
            align-items: center;
            gap: 12px;
            margin-bottom: 48px;
        }
        
        .logo-icon {
            width: 40px;
            height: 40px;
            background: #6366f1;
            border-radius: 10px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 20px;
        }
        
        .logo-text {
            display: flex;
            flex-direction: column;
        }
        
        .logo-text strong {
            font-size: 15px;
            font-weight: 600;
            color: #1f2937;
        }
        
        .logo-text span {
            font-size: 13px;
            color: #6b7280;
        }
        
        .nav-section {
            margin-bottom: 32px;
        }
        
        .nav-label {
            font-size: 11px;
            font-weight: 600;
            color: #9ca3af;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            margin-bottom: 12px;
        }
        
        .nav-item {
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 10px 12px;
            border-radius: 8px;
            color: #6b7280;
            text-decoration: none;
            font-size: 14px;
            transition: all 0.2s;
            cursor: pointer;
        }
        
        .nav-item:hover {
            background: #f3f4f6;
            color: #1f2937;
        }
        
        .nav-item.active {
            background: #eff6ff;
            color: #2563eb;
            font-weight: 500;
        }
        
        .nav-item-icon {
            width: 20px;
            height: 20px;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        
        .user-section {
            margin-top: auto;
            padding-top: 24px;
            border-top: 1px solid #e5e7eb;
        }
        
        .user-info {
            display: flex;
            align-items: center;
            gap: 12px;
        }
        
        .user-avatar {
            width: 40px;
            height: 40px;
            background: #6366f1;
            border-radius: 50%;
            display: flex;
            align-items: center;
            justify-content: center;
            color: white;
            font-weight: 600;
            font-size: 14px;
        }
        
        .user-details strong {
            display: block;
            font-size: 14px;
            color: #1f2937;
            font-weight: 500;
        }
        
        .user-details span {
            font-size: 12px;
            color: #9ca3af;
        }
        
        .main-content {
            margin-left: 260px;
            padding: 32px 40px;
            min-height: 100vh;
        }
        
        .header {
            margin-bottom: 32px;
        }
        
        .header-top {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 8px;
        }
        
        .header h1 {
            font-size: 28px;
            font-weight: 600;
            color: #1f2937;
            margin-bottom: 4px;
        }
        
        .header p {
            font-size: 14px;
            color: #6b7280;
        }
        
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
            gap: 20px;
            margin-bottom: 32px;
        }
        
        .stat-card {
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 12px;
            padding: 24px;
            transition: all 0.2s;
        }
        
        .stat-card:hover {
            box-shadow: 0 4px 12px rgba(0,0,0,0.05);
        }
        
        .stat-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 16px;
        }
        
        .stat-title {
            font-size: 14px;
            color: #6b7280;
            font-weight: 500;
        }
        
        .stat-icon {
            width: 36px;
            height: 36px;
            border-radius: 8px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 18px;
        }
        
        .stat-icon.blue { background: #dbeafe; }
        .stat-icon.green { background: #d1fae5; }
        .stat-icon.purple { background: #e9d5ff; }
        .stat-icon.orange { background: #fed7aa; }
        
        .stat-value {
            font-size: 32px;
            font-weight: 700;
            color: #1f2937;
            margin-bottom: 8px;
        }
        
        .stat-footer {
            font-size: 13px;
            color: #6b7280;
        }
        
        .stat-footer.success {
            color: #10b981;
        }
        
        .content-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
            margin-bottom: 32px;
        }
        
        .card {
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 12px;
            padding: 32px;
        }
        
        .card-header {
            display: flex;
            align-items: center;
            gap: 12px;
            margin-bottom: 24px;
        }
        
        .card-icon {
            width: 24px;
            height: 24px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 20px;
        }
        
        .card-title {
            font-size: 18px;
            font-weight: 600;
            color: #1f2937;
        }
        
        .form-group {
            margin-bottom: 24px;
        }
        
        .form-label {
            display: block;
            font-size: 14px;
            font-weight: 500;
            color: #374151;
            margin-bottom: 8px;
        }
        
        .form-textarea {
            width: 100%;
            height: 180px;
            padding: 12px 16px;
            border: 1px solid #d1d5db;
            border-radius: 8px;
            font-size: 14px;
            font-family: 'SF Mono', Monaco, monospace;
            resize: vertical;
            transition: all 0.2s;
            background: #fafbfc;
        }
        
        .form-textarea:focus {
            outline: none;
            border-color: #6366f1;
            background: white;
            box-shadow: 0 0 0 3px rgba(99, 102, 241, 0.1);
        }
        
        .btn-primary {
            width: 100%;
            padding: 12px 20px;
            background: #6366f1;
            color: white;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
            transition: all 0.2s;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
        }
        
        .btn-primary:hover:not(:disabled) {
            background: #4f46e5;
            transform: translateY(-1px);
        }
        
        .btn-primary:disabled {
            background: #d1d5db;
            cursor: not-allowed;
        }
        
        .chart-placeholder {
            height: 280px;
            background: #f9fafb;
            border-radius: 8px;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            color: #9ca3af;
        }
        
        .chart-placeholder-icon {
            font-size: 48px;
            margin-bottom: 12px;
            opacity: 0.5;
        }
        
        .chart-placeholder-text {
            font-size: 14px;
            font-weight: 500;
        }
        
        .chart-placeholder-subtext {
            font-size: 13px;
            margin-top: 4px;
        }
        
        .progress-section {
            display: none;
        }
        
        .progress-section.active {
            display: block;
        }
        
        .progress-bar-container {
            height: 6px;
            background: #e5e7eb;
            border-radius: 999px;
            overflow: hidden;
            margin: 20px 0;
        }
        
        .progress-bar-fill {
            height: 100%;
            background: linear-gradient(90deg, #6366f1 0%, #8b5cf6 100%);
            width: 0%;
            transition: width 0.3s ease;
        }
        
        .progress-info {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 16px;
            margin-top: 20px;
        }
        
        .progress-item {
            text-align: center;
            padding: 16px;
            background: #f9fafb;
            border-radius: 8px;
        }
        
        .progress-item-value {
            font-size: 20px;
            font-weight: 700;
            color: #6366f1;
            margin-bottom: 4px;
        }
        
        .progress-item-label {
            font-size: 12px;
            color: #6b7280;
            font-weight: 500;
        }
        
        .status-message {
            padding: 12px 16px;
            border-radius: 8px;
            font-size: 14px;
            margin: 16px 0;
        }
        
        .status-message.info {
            background: #eff6ff;
            color: #1e40af;
            border: 1px solid #dbeafe;
        }
        
        .status-message.success {
            background: #f0fdf4;
            color: #166534;
            border: 1px solid #bbf7d0;
        }
        
        .status-message.error {
            background: #fef2f2;
            color: #991b1b;
            border: 1px solid #fecaca;
        }
        
        .results-card {
            display: none;
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 12px;
            padding: 40px;
            text-align: center;
        }
        
        .results-card.active {
            display: block;
        }
        
        .results-icon {
            width: 80px;
            height: 80px;
            background: linear-gradient(135deg, #10b981 0%, #059669 100%);
            border-radius: 50%;
            display: flex;
            align-items: center;
            justify-content: center;
            margin: 0 auto 24px;
            font-size: 40px;
            color: white;
        }
        
        .results-title {
            font-size: 24px;
            font-weight: 600;
            color: #1f2937;
            margin-bottom: 12px;
        }
        
        .results-subtitle {
            font-size: 14px;
            color: #6b7280;
            margin-bottom: 32px;
        }
        
        .btn-download {
            padding: 12px 32px;
            background: #10b981;
            color: white;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
            transition: all 0.2s;
            display: inline-flex;
            align-items: center;
            gap: 8px;
        }
        
        .btn-download:hover {
            background: #059669;
            transform: translateY(-1px);
        }
        
        .modal-overlay {
            display: none;
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            background: rgba(0, 0, 0, 0.5);
            z-index: 1000;
            align-items: center;
            justify-content: center;
        }
        
        .modal-overlay.active {
            display: flex;
        }
        
        .modal {
            background: white;
            border-radius: 12px;
            max-width: 600px;
            width: 90%;
            max-height: 80vh;
            overflow-y: auto;
            box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04);
        }
        
        .modal-header {
            padding: 24px 32px;
            border-bottom: 1px solid #e5e7eb;
            display: flex;
            align-items: center;
            gap: 12px;
        }
        
        .modal-icon {
            width: 40px;
            height: 40px;
            background: #dbeafe;
            border-radius: 8px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 20px;
        }
        
        .modal-title {
            font-size: 20px;
            font-weight: 600;
            color: #1f2937;
        }
        
        .modal-body {
            padding: 32px;
        }
        
        .modal-body h3 {
            font-size: 16px;
            font-weight: 600;
            color: #1f2937;
            margin-bottom: 12px;
        }
        
        .modal-body p {
            font-size: 14px;
            color: #6b7280;
            line-height: 1.6;
            margin-bottom: 16px;
        }
        
        .modal-body ul {
            margin: 16px 0;
            padding-left: 24px;
        }
        
        .modal-body li {
            font-size: 14px;
            color: #6b7280;
            margin-bottom: 8px;
        }
        
        .modal-footer {
            padding: 24px 32px;
            border-top: 1px solid #e5e7eb;
            display: flex;
            gap: 12px;
            justify-content: flex-end;
        }
        
        .btn-secondary {
            padding: 10px 24px;
            background: #f3f4f6;
            color: #374151;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
            transition: all 0.2s;
        }
        
        .btn-secondary:hover {
            background: #e5e7eb;
        }
        
        .btn-accept {
            padding: 10px 24px;
            background: #10b981;
            color: white;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 500;
            cursor: pointer;
            transition: all 0.2s;
        }
        
        .btn-accept:hover {
            background: #059669;
        }
        
        @media (max-width: 1024px) {
            .sidebar {
                transform: translateX(-100%);
            }
            
            .main-content {
                margin-left: 0;
            }
            
            .content-grid {
                grid-template-columns: 1fr;
            }
        }
    </style>
</head>
<body>
    <div class="sidebar">
        <div class="logo-section">
            <div class="logo-icon">🚗</div>
            <div class="logo-text">
                <strong>SIMIT</strong>
                <span>Consultas</span>
            </div>
        </div>
        
        <div class="nav-section">
            <div class="nav-label">Principal</div>
            <a class="nav-item active">
                <span class="nav-item-icon">📊</span>
                <span>Dashboard</span>
            </a>
        </div>
        
        <div class="user-section">
            <div class="user-info">
                <div class="user-avatar">A</div>
                <div class="user-details">
                    <strong>Administrador</strong>
                    <span>Sistema</span>
                </div>
            </div>
        </div>
    </div>
    
    <div class="main-content">
        <div class="header">
            <div class="header-top">
                <div>
                    <h1>Dashboard</h1>
                    <p>Sistema de consulta de infracciones vehiculares</p>
                </div>
            </div>
        </div>
        
        <div class="stats-grid">
            <div class="stat-card">
                <div class="stat-header">
                    <span class="stat-title">Total de Consultas</span>
                    <div class="stat-icon blue">📋</div>
                </div>
                <div class="stat-value" id="statTotal">0</div>
                <div class="stat-footer">Placas consultadas</div>
            </div>
            
            <div class="stat-card">
                <div class="stat-header">
                    <span class="stat-title">Consultas Exitosas</span>
                    <div class="stat-icon green">✓</div>
                </div>
                <div class="stat-value" id="statSuccess">0</div>
                <div class="stat-footer success">Completadas hoy</div>
            </div>
            
            <div class="stat-card">
                <div class="stat-header">
                    <span class="stat-title">En Proceso</span>
                    <div class="stat-icon purple">⏳</div>
                </div>
                <div class="stat-value" id="statPending">0</div>
                <div class="stat-footer">Procesando ahora</div>
            </div>
            
            <div class="stat-card">
                <div class="stat-header">
                    <span class="stat-title">Progreso Actual</span>
                    <div class="stat-icon orange">📈</div>
                </div>
                <div class="stat-value" id="statProgress">0%</div>
                <div class="stat-footer">Del proceso activo</div>
            </div>
        </div>
        
        <div class="content-grid" id="mainContent">
            <div class="card">
                <div class="card-header">
                    <span class="card-icon">📄</span>
                    <h2 class="card-title">Consultar Placas / Cédulas</h2>
                </div>
                
                <div class="form-group">
                    <label class="form-label">Ingrese las placas vehiculares o cédulas (una por línea)</label>
                    <textarea 
                        id="placasInput" 
                        class="form-textarea" 
                        placeholder="Ejemplo:&#10;ABC123&#10;DEF456&#10;1234567890"
                    ></textarea>
                </div>
                
                <button id="startBtn" class="btn-primary" onclick="mostrarModalConsentimiento()">
                    <span>▶</span>
                    <span>Iniciar Consulta</span>
                </button>
                
                <div id="progressSection" class="progress-section">
                    <div class="status-message info">
                        <span id="statusText">Iniciando proceso...</span>
                    </div>
                    
                    <div class="progress-bar-container">
                        <div id="progressBar" class="progress-bar-fill"></div>
                    </div>
                    
                    <div class="progress-info">
                        <div class="progress-item">
                            <div class="progress-item-value" id="currentPlate">-</div>
                            <div class="progress-item-label">Placa/Cédula Actual</div>
                        </div>
                        <div class="progress-item">
                            <div class="progress-item-value" id="processCount">0/0</div>
                            <div class="progress-item-label">Procesadas</div>
                        </div>
                        <div class="progress-item">
                            <div class="progress-item-value" id="processState">Iniciando</div>
                            <div class="progress-item-label">Estado</div>
                        </div>
                    </div>
                </div>
            </div>
            
            <div class="card">
                <div class="card-header">
                    <span class="card-icon">📊</span>
                    <h2 class="card-title">Estadísticas</h2>
                </div>
                
                <div class="chart-placeholder">
                    <div class="chart-placeholder-icon">📈</div>
                    <div class="chart-placeholder-text">Gráfico de consultas</div>
                    <div class="chart-placeholder-subtext">Próximamente disponible</div>
                </div>
            </div>
        </div>
        
        <div id="resultsCard" class="results-card">
            <div class="results-icon">✓</div>
            <h3 class="results-title">Proceso completado exitosamente</h3>
            <p class="results-subtitle">El reporte Excel ha sido generado con dos hojas: Resumen Visual y Datos Detallados</p>
            <button class="btn-download" onclick="descargarExcel()">
                <span>⬇</span>
                <span>Descargar Reporte Excel Completo</span>
            </button>
        </div>
    </div>

    <div id="modalConsentimiento" class="modal-overlay">
        <div class="modal">
            <div class="modal-header">
                <div class="modal-icon">🔒</div>
                <h2 class="modal-title">Tratamiento de Datos Personales</h2>
            </div>
            
            <div class="modal-body">
                <h3>Política de Privacidad y Protección de Datos</h3>
                
                <p>Antes de proceder con la consulta, es necesario que lea y acepte el siguiente tratamiento de datos personales:</p>
                
                <h3>1. Datos que se procesarán</h3>
                <p>La consulta procesará los siguientes datos:</p>
                <ul>
                    <li>Números de placas vehiculares</li>
                    <li>Números de cédulas de ciudadanía</li>
                    <li>Información de multas e infracciones de tránsito asociadas</li>
                    <li>Capturas de pantalla de los resultados de consulta</li>
                </ul>
                
                <h3>2. Finalidad del tratamiento</h3>
                <p>Los datos serán utilizados exclusivamente para:</p>
                <ul>
                    <li>Consultar el estado de multas e infracciones de tránsito en el sistema SIMIT</li>
                    <li>Generar reportes de control de multas de la empresa</li>
                    <li>Facilitar la gestión administrativa del parque automotor</li>
                </ul>
                
                <h3>3. Responsable del tratamiento</h3>
                <p>La empresa es responsable del tratamiento de los datos personales y garantiza:</p>
                <ul>
                    <li>Confidencialidad de la información procesada</li>
                    <li>Uso exclusivo para fines laborales y administrativos</li>
                    <li>Almacenamiento seguro de los reportes generados</li>
                    <li>No compartir los datos con terceros no autorizados</li>
                </ul>
                
                <h3>4. Derechos del titular</h3>
                <p>Los titulares de los datos tienen derecho a:</p>
                <ul>
                    <li>Conocer, actualizar y rectificar sus datos</li>
                    <li>Solicitar la supresión de los datos cuando sea procedente</li>
                    <li>Revocar la autorización otorgada</li>
                    <li>Acceder de forma gratuita a sus datos personales</li>
                </ul>
                
                <p style="margin-top: 20px; padding: 16px; background: #fef3c7; border-radius: 8px; border: 1px solid #fbbf24;">
                    <strong>⚠️ Importante:</strong> Al aceptar, usted confirma que cuenta con la autorización de los titulares de los datos personales para realizar esta consulta y que el procesamiento se realiza conforme a la Ley 1581 de 2012 y el Decreto 1377 de 2013 sobre protección de datos personales en Colombia.
                </p>
            </div>
            
            <div class="modal-footer">
                <button class="btn-secondary" onclick="cerrarModalConsentimiento()">Cancelar</button>
                <button class="btn-accept" onclick="aceptarYContinuar()">Acepto el Tratamiento de Datos</button>
            </div>
        </div>
    </div>

    <script>
        let intervalId = null;
        let procesoIniciado = false;
        let consentimientoAceptado = false;
        
        function mostrarModalConsentimiento() {
            const placasTexto = document.getElementById('placasInput').value.trim();
            
            if (!placasTexto) {
                alert('Por favor, ingrese al menos una placa o cédula.');
                return;
            }
            
            document.getElementById('modalConsentimiento').classList.add('active');
        }
        
        function cerrarModalConsentimiento() {
            document.getElementById('modalConsentimiento').classList.remove('active');
            consentimientoAceptado = false;
        }
        
        function aceptarYContinuar() {
            consentimientoAceptado = true;
            document.getElementById('modalConsentimiento').classList.remove('active');
            iniciarProceso();
        }
        
        function iniciarProceso() {
            if (!consentimientoAceptado) {
                alert('Debe aceptar el tratamiento de datos para continuar.');
                return;
            }
            
            const placasTexto = document.getElementById('placasInput').value.trim();
            
            if (!placasTexto) {
                alert('Por favor, ingrese al menos una placa o cédula.');
                return;
            }
            
            const placasArray = placasTexto.split('\\n').filter(p => p.trim());
            
            if (placasArray.length === 0) {
                alert('No se encontraron datos válidos.');
                return;
            }
            
            procesoIniciado = true;
            document.getElementById('statTotal').textContent = placasArray.length;
            document.getElementById('statPending').textContent = placasArray.length;
            
            const btn = document.getElementById('startBtn');
            btn.disabled = true;
            btn.innerHTML = '<span>⏳</span><span>Procesando...</span>';
            
            document.getElementById('progressSection').classList.add('active');
            document.getElementById('resultsCard').classList.remove('active');
            
            fetch('/iniciar_proceso', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({
                    placas: placasTexto,
                    aceptacion_datos: consentimientoAceptado
                })
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    intervalId = setInterval(actualizarProgreso, 1000);
                } else {
                    throw new Error(data.error || 'Error desconocido');
                }
            })
            .catch(error => {
                alert('Error al iniciar proceso: ' + error.message);
                resetearUI();
            });
        }
        
        function actualizarProgreso() {
            if (!procesoIniciado) return;
            
            fetch('/progreso')
            .then(response => response.json())
            .then(data => {
                const porcentaje = Math.max(0, Math.min(100, data.porcentaje || 0));
                
                document.getElementById('progressBar').style.width = porcentaje + '%';
                document.getElementById('statProgress').textContent = porcentaje.toFixed(1) + '%';
                
                document.getElementById('currentPlate').textContent = data.placa_actual || '-';
                document.getElementById('processCount').textContent = `${data.procesadas || 0}/${data.total || 0}`;
                document.getElementById('processState').textContent = data.estado || 'Procesando';
                
                document.getElementById('statSuccess').textContent = data.procesadas || 0;
                document.getElementById('statPending').textContent = Math.max(0, (data.total || 0) - (data.procesadas || 0));
                
                const statusMsg = document.getElementById('statusText');
                const statusContainer = statusMsg.parentElement;
                statusMsg.textContent = data.mensaje || 'Procesando...';
                
                statusContainer.className = 'status-message';
                
                if (data.estado === 'completed') {
                    statusContainer.classList.add('success');
                    document.getElementById('progressBar').style.width = '100%';
                    document.getElementById('statProgress').textContent = '100%';
                    
                    clearInterval(intervalId);
                    procesoIniciado = false;
                    resetearUI();
                    
                    setTimeout(() => {
                        document.getElementById('resultsCard').classList.add('active');
                        document.getElementById('progressSection').classList.remove('active');
                    }, 1500);
                    
                } else if (data.estado === 'error') {
                    statusContainer.classList.add('error');
                    clearInterval(intervalId);
                    procesoIniciado = false;
                    resetearUI();
                } else {
                    statusContainer.classList.add('info');
                }
            })
            .catch(error => {
                console.error('Error:', error);
            });
        }
        
        function resetearUI() {
            const btn = document.getElementById('startBtn');
            btn.disabled = false;
            btn.innerHTML = '<span>▶</span><span>Iniciar Consulta</span>';
            consentimientoAceptado = false;
        }
        
        function descargarExcel() {
            const btn = event.target;
            btn.disabled = true;
            btn.innerHTML = '<span>⏳</span><span>Descargando...</span>';
            
            fetch('/descargar_excel')
            .then(response => {
                if (!response.ok) throw new Error('Error en la descarga');
                return response.blob();
            })
            .then(blob => {
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = `reporte_simit_${new Date().toISOString().slice(0,10)}.xlsx`;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                window.URL.revokeObjectURL(url);
                
                btn.disabled = false;
                btn.innerHTML = '<span>⬇</span><span>Descargar Reporte Excel Completo</span>';
            })
            .catch(error => {
                btn.disabled = false;
                btn.innerHTML = '<span>⬇</span><span>Descargar Reporte Excel Completo</span>';
                alert('Error al descargar: ' + error.message);
            });
        }
    </script>
</body>
</html>
'''

if __name__ == '__main__':
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host='0.0.0.0', port=port)