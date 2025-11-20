from flask import Flask, render_template, request, send_file, flash
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
import os
import pdfplumber
import re
from datetime import datetime

app = Flask(__name__)
app.secret_key = 'clave'

# 📂 Configuración de carpetas
UPLOAD_FOLDER = "uploads"
DATA_FOLDER = os.path.join(os.getcwd(), "data")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(DATA_FOLDER, exist_ok=True)

# 📌 Configuración de archivos permitidos
ALLOWED_EXTENSIONS = {'pdf'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def extraer_datos_pagina1(texto):
    """Extrae datos de la primera página"""
    datos = {}
    
    patrones_pagina1 = {
        'FACTURA_ELECTRONICA': r'FACTURA ELECTRÓNICA DE VENTA:\s*([\d\s\-\–]+)',
        'FECHA_CORTE_NOVEDADES': r'FECHA CORTE NOVEDADES:\s*([A-Za-z]+\s*\d+\/\d+)',
        'TOTAL_A_PAGAR': r'TOTAL A PAGAR:\s*([$\s]*([\d\.,]+))',
        'CODIGO_CLIENTE': r'CÓDIGO CLIENTE:\s*(\d+)'
    }
    
    for campo, patron in patrones_pagina1.items():
        coincidencia = re.search(patron, texto)
        if coincidencia:
            if campo == 'TOTAL_A_PAGAR' and len(coincidencia.groups()) > 1:
                datos[campo] = f"${coincidencia.group(2)}"
            else:
                datos[campo] = coincidencia.group(1).strip()
        else:
            datos[campo] = "No encontrado"
    
    return datos

def extraer_impuestos_pagina2(texto):
    """Extrae datos de impuestos de la página 2"""
    impuestos = {}
    
    patrones_impuestos = {
        'TOTAL_IVA': r'Total IVA\s*([$\s]*([\d\.,\-]+))',
        'TOTAL_RETE_ICA': r'Total Rete ICA\s*([$\s]*([\d\.,\-]+))',
        'TOTAL_IMPUESTO_CONSUMO': r'Total Impuesto al Consumo\s*([$\s]*([\d\.,\-]+))'
    }
    
    for impuesto, patron in patrones_impuestos.items():
        coincidencia = re.search(patron, texto)
        if coincidencia:
            if len(coincidencia.groups()) > 1:
                valor = coincidencia.group(2)
                if valor.replace(',', '').replace('.', '').replace('-', '').isdigit():
                    if not valor.startswith('$'):
                        valor = f"${valor}"
                impuestos[impuesto] = valor
            else:
                impuestos[impuesto] = coincidencia.group(1).strip()
        else:
            impuestos[impuesto] = "$0.00"
    
    return impuestos

def extraer_detalle_cloud(texto_pagina, numero_pagina):
    """Extrae específicamente los servicios de DETALLE CLOUD - CORREGIDO PARA SUBTOTAL"""
    servicios_cloud = []
    
    print("🔍 BUSCANDO DETALLE CLOUD ESPECÍFICAMENTE...")
    
    # Buscar la sección de DETALLE CLOUD
    if 'DETALLE CLOUD' in texto_pagina.upper():
        print("✅ DETALLE CLOUD ENCONTRADO EN EL TEXTO")
        
        # Buscar Amazon AWS específicamente con el formato de tabla
        # El formato es: Descripción | Licencias | Fecha Inicio | Fecha Fin | Valor Unitario | Subtotal | Total
        patron_aws = r'Amazon AWS.*?(\d+)\s+(\d{8})\s+(\d{8})\s+\$\s*([\d\.,]+)\s+\$\s*([\d\.,]+)\s+\$\s*([\d\.,]+)'
        coincidencia = re.search(patron_aws, texto_pagina)
        
        if coincidencia:
            licencias = coincidencia.group(1)
            fecha_ini = coincidencia.group(2)
            fecha_fin = coincidencia.group(3)
            valor_unitario = coincidencia.group(4)
            subtotal = coincidencia.group(6)  # ⬅️ TOMAR EL ÚLTIMO VALOR ($) QUE ES EL TOTAL/SUBTOTAL
            print(f"💰 Valores encontrados - Unitario: ${valor_unitario}, Subtotal: ${subtotal}")
            
            # Usar el SUBTOTAL (última columna) en lugar del valor unitario
            servicio = {
                'CODIGO': 'AWS-CLOUD',
                'DESCRIPCION': f'Amazon Web Services - {licencias} licencias',
                'DESDE': f"{fecha_ini[:4]}-{fecha_ini[4:6]}-{fecha_ini[6:8]}" if fecha_ini else '',
                'HASTA': f"{fecha_fin[:4]}-{fecha_fin[4:6]}-{fecha_fin[6:8]}" if fecha_fin else '',
                'SUBTOTAL$': f"${subtotal}",  # ⬅️ USAR SUBTOTAL, NO VALOR UNITARIO
                'CATEGORIA': 'DETALLE CLOUD',
                'PAGINA': numero_pagina
            }
            servicios_cloud.append(servicio)
            print(f"✅ DETALLE CLOUD: Amazon AWS - ${subtotal}")
        
        # Si no encontramos con el patrón de tabla, buscar directamente el último valor $
        elif 'Amazon AWS' in texto_pagina:
            print("🔍 Búsqueda alternativa para Amazon AWS...")
            
            # Buscar todos los valores $ después de Amazon AWS y tomar el último (que debería ser el subtotal)
            patron_alternativo = r'Amazon AWS.*?(\$\s*[\d\.,]+)(?:\s*\$\s*[\d\.,]+)*\s*\$\s*([\d\.,]+)'
            coincidencia_alt = re.search(patron_alternativo, texto_pagina)
            
            if coincidencia_alt:
                subtotal = coincidencia_alt.group(2)  # ⬅️ TOMAR EL ÚLTIMO VALOR
                print(f"💰 Subtotal alternativo encontrado: ${subtotal}")
                
                servicio = {
                    'CODIGO': 'AWS-CLOUD',
                    'DESCRIPCION': 'Amazon Web Services - Servicios Cloud',
                    'DESDE': '',
                    'HASTA': '',
                    'SUBTOTAL$': f"${subtotal}",
                    'CATEGORIA': 'DETALLE CLOUD',
                    'PAGINA': numero_pagina
                }
                servicios_cloud.append(servicio)
    
    return servicios_cloud

def buscar_servicios_cloud_especificos(texto_pagina, numero_pagina):
    """Busca específicamente servicios de Cloud que no se detectaron antes"""
    servicios_cloud = []
    
    # Buscar CLARO CLOUD específicamente - SOLO UNA VEZ
    if 'CLARO CLOUD' in texto_pagina.upper():
        print("🔍 Buscando servicios de CLARO CLOUD...")
        
        # Buscar el código FLP0000592 que es para AWS - SOLO UNA VEZ
        patron_claro_cloud = r'(FLP0000592)\s+(IaaS/PaaS.*?AWS.*?Amazon Web Service).*?\$\s*([\d\.,]+)'
        coincidencia = re.search(patron_claro_cloud, texto_pagina)
        
        if coincidencia:
            codigo = coincidencia.group(1)
            descripcion = coincidencia.group(2).strip()
            subtotal = coincidencia.group(3)
            
            servicio = {
                'CODIGO': codigo,
                'DESCRIPCION': descripcion,
                'DESDE': '',  # ⬅️ VACÍO si no hay fecha en el PDF
                'HASTA': '',  # ⬅️ VACÍO si no hay fecha en el PDF
                'SUBTOTAL$': f"${subtotal}",
                'CATEGORIA': 'CLARO CLOUD',
                'PAGINA': numero_pagina
            }
            servicios_cloud.append(servicio)
            print(f"✅ CLARO CLOUD encontrado: {codigo} - ${subtotal}")
    
    return servicios_cloud

def extraer_servicios_por_categorias(texto_pagina, numero_pagina):
    """Extrae servicios agrupados por categorías/tablas como en el PDF - SOLO EVITA DUPLICADOS EN CLOUD"""
    categorias_servicios = {}
    categoria_actual = "OTROS SERVICIOS"
    
    lineas = texto_pagina.split('\n')
    
    for i, linea in enumerate(lineas):
        linea = linea.strip()
        linea_upper = linea.upper()
        
        # DETECCIÓN DE CATEGORÍAS
        if 'CLARO CLOUD' in linea_upper and not any(palabra in linea_upper for palabra in ['CODIGO', 'DESCRIPCION', 'CANTIDAD']):
            categoria_actual = 'CLARO CLOUD'
            if categoria_actual not in categorias_servicios:
                categorias_servicios[categoria_actual] = []
            print(f"🌩️ Categoría detectada: {categoria_actual}")
            continue
            
        if 'DETALLE CLOUD' in linea_upper and not any(palabra in linea_upper for palabra in ['CODIGO', 'DESCRIPCION', 'CANTIDAD']):
            categoria_actual = 'DETALLE CLOUD'
            if categoria_actual not in categorias_servicios:
                categorias_servicios[categoria_actual] = []
            print(f"🌩️ Categoría detectada: {categoria_actual}")
            continue
        
        # Detectar otras categorías
        categorias_detectables = [
            'IP DATA EXTRANET LOCAL', 'IP DATA INTRANET LOCAL',
            'FIREWALL COMCEL', 'INTERNET DEDICADO COMCEL', 'PAQUETE HOSTING',
            'MPLS EXTRANET LOCAL', 'MPLS INTRANET DOMESTIC', 'MPLS INTRANET LOCAL',
            'ALIANZAS', 
            'COMCEL IP DATA SERVICES - EXTRANET - LOCAL',
            'E-BUSINESS DEDICATED LEVEL 1', 'E-BUSINESS DEDICATED LEVEL 2',
            'E-BUSINESS WEB DEVELOPMENT', 'LAN/WAN ADMINISTRADA', 'PBX ADMINISTRADA',
            'PL ETHERNET', 'SERVICIOS ESPECIALES DATACENTER', 'VIDEOCONFERENCIA',
            'IP DATA', 'INTERNET', 'MPLS', 'OTROS'
        ]
        
        for categoria in categorias_detectables:
            if categoria in linea_upper:
                es_encabezado = (
                    linea_upper == categoria or
                    linea_upper.startswith(categoria + ' ') or
                    linea_upper.endswith(' ' + categoria) or
                    'DETALLE' in linea_upper and categoria in linea_upper
                )
                
                if es_encabezado and not any(palabra in linea_upper for palabra in ['CODIGO', 'DESCRIPCION', 'CANTIDAD']):
                    categoria_actual = categoria
                    if categoria_actual not in categorias_servicios:
                        categorias_servicios[categoria_actual] = []
                    print(f"📂 Categoría detectada: {categoria_actual}")
                    break
        
        # ⚠️ SOLO EVITAR DUPLICADOS EN CLOUD - LOS DEMÁS SÍ PUEDEN SER REPETIDOS
        if categoria_actual in ['CLARO CLOUD', 'DETALLE CLOUD']:
            continue  # NO procesar Cloud aquí, ya lo hacemos en funciones especiales
        
        # Buscar servicios normales (para todas las otras categorías) - ✅ PERMITIR REPETIDOS
        patron_servicio = r'^([A-Z]{2,4}\d{3,7})\s+(.+?)\s+(\d+)\s+(\d{4}-\d{2}-\d{2})\s+(\d{4}-\d{2}-\d{2})\s+\$\s*([\d\.,]+)\s+\$\s*([\d\.,]+)\s*\$\s*([\d\.,]+)'
        coincidencia = re.search(patron_servicio, linea)
        
        if coincidencia:
            codigo = coincidencia.group(1)
            descripcion = coincidencia.group(2).strip()
            desde = coincidencia.group(4)
            hasta = coincidencia.group(5)
            subtotal = coincidencia.group(8)
            
            # VERIFICAR que las fechas existen en la línea (no son valores por defecto)
            fechas_en_linea = desde in linea and hasta in linea
            
            if subtotal and subtotal.replace(',', '').replace('.', '').isdigit():
                servicio = {
                    'CODIGO': codigo,
                    'DESCRIPCION': descripcion,
                    'DESDE': desde if fechas_en_linea else '',  # ⬅️ VACÍO si no hay fecha
                    'HASTA': hasta if fechas_en_linea else '',  # ⬅️ VACÍO si no hay fecha
                    'SUBTOTAL$': f"${subtotal}",
                    'CATEGORIA': categoria_actual,
                    'PAGINA': numero_pagina
                }
                
                if categoria_actual not in categorias_servicios:
                    categorias_servicios[categoria_actual] = []
                
                # ✅ PERMITIR REPETIDOS EN TODAS LAS CATEGORÍAS EXCEPTO CLOUD
                categorias_servicios[categoria_actual].append(servicio)
                print(f"✅ {categoria_actual}: {codigo} - ${subtotal}")
    
    return categorias_servicios

def extraer_todos_los_servicios_por_tablas(pdf_path):
    """Extrae TODOS los servicios manteniendo la estructura de tablas del PDF - SOLO EVITA DUPLICADOS EN CLOUD"""
    todas_categorias = {}
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for numero_pagina in range(2, len(pdf.pages)):
                pagina = pdf.pages[numero_pagina]
                texto_pagina = pagina.extract_text() or ""
                
                print(f"\n{'='*50}")
                print(f"📄 PROCESANDO PÁGINA {numero_pagina + 1}")
                print(f"{'='*50}")
                
                # PRIMERO: Buscar DETALLE CLOUD específicamente (SOLO UNA VEZ)
                servicios_detalle_cloud = extraer_detalle_cloud(texto_pagina, numero_pagina + 1)
                if servicios_detalle_cloud:
                    # ⚠️ SOLO EN CLOUD: Agregar solo si no existe ya
                    if 'DETALLE CLOUD' not in todas_categorias:
                        todas_categorias['DETALLE CLOUD'] = servicios_detalle_cloud
                        print(f"✅ DETALLE CLOUD: {len(servicios_detalle_cloud)} servicios encontrados")
                    else:
                        print(f"⚠️ DETALLE CLOUD ya existe, omitiendo duplicado")
                
                # SEGUNDO: Buscar servicios cloud específicos (SOLO UNA VEZ)
                servicios_cloud = buscar_servicios_cloud_especificos(texto_pagina, numero_pagina + 1)
                for servicio in servicios_cloud:
                    categoria = servicio['CATEGORIA']
                    # ⚠️ SOLO EN CLOUD: Agregar solo si no existe ya
                    if categoria not in todas_categorias:
                        todas_categorias[categoria] = [servicio]
                        print(f"✅ {categoria}: {servicio['CODIGO']} - ${servicio['SUBTOTAL$']}")
                    else:
                        print(f"⚠️ {categoria} ya existe, omitiendo duplicado")
                
                # TERCERO: Extraer servicios por categorías normales - ✅ PERMITIR REPETIDOS
                categorias_pagina = extraer_servicios_por_categorias(texto_pagina, numero_pagina + 1)
                
                # Combinar con categorías existentes - ✅ PERMITIR REPETIDOS EN TODAS LAS CATEGORÍAS NORMALES
                for categoria, servicios in categorias_pagina.items():
                    if categoria not in todas_categorias:
                        todas_categorias[categoria] = servicios
                    else:
                        # ✅ AGREGAR TODOS LOS SERVICIOS (INCLUYENDO REPETIDOS) PARA CATEGORÍAS NORMALES
                        # ⚠️ SOLO EVITAR DUPLICADOS EN CLOUD
                        if categoria in ['CLARO CLOUD', 'DETALLE CLOUD']:
                            print(f"⚠️ {categoria} ya procesado, omitiendo servicios duplicados")
                        else:
                            # ✅ PERMITIR REPETIDOS EN CATEGORÍAS NORMALES
                            todas_categorias[categoria].extend(servicios)
                            print(f"✅ Agregados {len(servicios)} servicios a {categoria} (pueden incluir repetidos)")
                
                print(f"📊 Categorías en página {numero_pagina + 1}: {list(categorias_pagina.keys())}")
    
    except Exception as e:
        print(f"Error extrayendo servicios: {e}")
    
    # Asegurarnos de que DETALLE CLOUD esté presente (aunque sea vacío)
    if 'DETALLE CLOUD' not in todas_categorias:
        todas_categorias['DETALLE CLOUD'] = []
        print("⚠️ DETALLE CLOUD no encontrado en ninguna página")
    
    # Mostrar estadísticas
    print(f"\n🎯 ESTADÍSTICAS FINALES:")
    for categoria, servicios in todas_categorias.items():
        print(f"   {categoria}: {len(servicios)} servicios")
        # Contar códigos únicos para ver duplicados
        codigos = [s['CODIGO'] for s in servicios]
        codigos_unicos = set(codigos)
        if len(codigos) != len(codigos_unicos):
            print(f"      ⚠️ Tiene {len(codigos) - len(codigos_unicos)} servicios repetidos")
        for servicio in servicios:
            print(f"      - {servicio['CODIGO']}: {servicio['SUBTOTAL$']}")
    
    total_servicios = sum(len(servicios) for servicios in todas_categorias.values())
    print(f"   TOTAL: {total_servicios} servicios en {len(todas_categorias)} categorías")
    
    return todas_categorias

def extraer_datos_completos_factura(pdf_path):
    """
    Extrae todos los datos de las primeras 2 páginas del PDF
    """
    datos_completos = {
        'informacion_general': {},
        'impuestos': {},
        'servicios': [],
        'subtotal_general': ''
    }
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            # Página 1 - Información general
            if len(pdf.pages) > 0:
                pagina1 = pdf.pages[0]
                texto_pagina1 = pagina1.extract_text() or ""
                datos_completos['informacion_general'] = extraer_datos_pagina1(texto_pagina1)
            
            # Página 2 - Impuestos
            if len(pdf.pages) > 1:
                pagina2 = pdf.pages[1]
                texto_pagina2 = pagina2.extract_text() or ""
                datos_completos['impuestos'] = extraer_impuestos_pagina2(texto_pagina2)
    
    except Exception as e:
        print(f"Error procesando PDF: {e}")
        flash(f'Error al procesar el PDF: {str(e)}', 'error')
    
    return datos_completos

# 📌 Ruta principal
@app.route("/")
def home():
    return render_template("home.html")

# 📄 Procesar PDF
@app.route("/upload-pdf", methods=["GET", "POST"])
def upload_pdf():
    if request.method == "POST":
        if 'pdf' not in request.files:
            flash('No se seleccionó ningún archivo', 'error')
            return render_template("upload_pdf.html")

        file = request.files['pdf']
        if file.filename == '':
            flash('No se seleccionó ningún archivo', 'error')
            return render_template("upload_pdf.html")

        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(UPLOAD_FOLDER, filename)
            file.save(filepath)

            # Extraer datos del PDF
            datos_factura = extraer_datos_completos_factura(filepath)

            # EXTRAER TODOS LOS SERVICIOS POR TABLAS/CATEGORÍAS
            servicios_por_categoria = extraer_todos_los_servicios_por_tablas(filepath)
            
            # CREAR EXCEL CON ESTRUCTURA DE TABLAS
            if servicios_por_categoria or datos_factura['informacion_general']:
                excel_path = os.path.join(UPLOAD_FOLDER, f"factura_detallada_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
                
                wb = Workbook()
                ws = wb.active
                ws.title = "Factura_Detallada"
                
                info_general = datos_factura['informacion_general']
                impuestos = datos_factura['impuestos']
                
                # 🔷 SECCIÓN 1: CUADRO DE RESUMEN (4 filas)
                ws.append(['RESUMEN DE FACTURA', '', '', '', ''])
                ws.append(['Factura Electrónica:', info_general.get('FACTURA_ELECTRONICA', 'No encontrado'), '', '', ''])
                ws.append(['Fecha Corte:', info_general.get('FECHA_CORTE_NOVEDADES', 'No encontrado'), 'Total IVA:', impuestos.get('TOTAL_IVA', 'No encontrado'), ''])
                ws.append(['Total a Pagar:', info_general.get('TOTAL_A_PAGAR', 'No encontrado'), 'Rete ICA:', impuestos.get('TOTAL_RETE_ICA', 'No encontrado'), ''])
                
                # 🔷 ESPACIO EN BLANCO
                ws.append(['', '', '', '', ''])
                ws.append(['', '', '', '', ''])
                
                # 🔷 SECCIÓN 2: SERVICIOS POR CATEGORÍAS/TABLAS - CON ORDEN ESPECÍFICO
                total_general = 0
                
                # ORDEN ESPECÍFICO DE CATEGORÍAS (como aparecen en el PDF)
                orden_categorias = [
                    'IP DATA',
                    'IP DATA EXTRANET LOCAL', 
                    'IP DATA INTRANET LOCAL',
                    'INTERNET',
                    'FIREWALL COMCEL',
                    'INTERNET DEDICADO COMCEL',
                    'PAQUETE HOSTING',
                    'MPLS',
                    'MPLS EXTRANET LOCAL',
                    'MPLS INTRANET DOMESTIC',
                    'MPLS INTRANET LOCAL',
                    'OTROS',
                    'ALIANZAS',
                    'CLARO CLOUD',
                    'COMCEL IP DATA SERVICES - EXTRANET - LOCAL',
                    'E-BUSINESS DEDICATED LEVEL 1',
                    'E-BUSINESS DEDICATED LEVEL 2', 
                    'E-BUSINESS WEB DEVELOPMENT',
                    'LAN/WAN ADMINISTRADA',
                    'PBX ADMINISTRADA',
                    'PL ETHERNET',
                    'SERVICIOS ESPECIALES DATACENTER',
                    'VIDEOCONFERENCIA',
                    'DETALLE CLOUD'  # ¡ÚLTIMO como en el PDF!
                ]
                
                # Primero procesar las categorías en orden específico
                categorias_procesadas = set()
                
                for categoria_ordenada in orden_categorias:
                    if categoria_ordenada in servicios_por_categoria and servicios_por_categoria[categoria_ordenada]:
                        servicios = servicios_por_categoria[categoria_ordenada]
                        categorias_procesadas.add(categoria_ordenada)
                        
                        # 🔹 ENCABEZADO DE CATEGORÍA
                        ws.append([categoria_ordenada, '', '', '', ''])
                        
                        # 🔹 ENCABEZADOS DE COLUMNAS
                        ws.append(['CODIGO', 'DESCRIPCION', 'DESDE', 'HASTA', 'SUBTOTAL$'])
                        
                        # 🔹 SERVICIOS DE ESTA CATEGORÍA
                        subtotal_categoria = 0
                        for servicio in servicios:
                            ws.append([
                                servicio['CODIGO'],
                                servicio['DESCRIPCION'],
                                servicio['DESDE'],  # ⬅️ Puede estar vacío
                                servicio['HASTA'],  # ⬅️ Puede estar vacío
                                servicio['SUBTOTAL$']
                            ])
                            
                            # Calcular subtotales
                            valor_str = servicio['SUBTOTAL$'].replace('$', '').replace(',', '')
                            try:
                                subtotal_categoria += float(valor_str)
                                total_general += float(valor_str)
                            except ValueError:
                                continue
                        
                        # 🔹 SUBTOTAL DE CATEGORÍA
                        nombre_corto = categoria_ordenada.split()[0] if categoria_ordenada.split() else categoria_ordenada
                        ws.append(['', f'SUBTOTAL {nombre_corto}', '', '', f"${subtotal_categoria:,.2f}"])
                        
                        # 🔹 ESPACIO ENTRE CATEGORÍAS
                        ws.append(['', '', '', '', ''])
                
                # Luego procesar cualquier categoría que no esté en la lista ordenada
                for categoria, servicios in servicios_por_categoria.items():
                    if categoria not in categorias_procesadas and servicios:
                        # 🔹 ENCABEZADO DE CATEGORÍA
                        ws.append([categoria, '', '', '', ''])
                        
                        # 🔹 ENCABEZADOS DE COLUMNAS
                        ws.append(['CODIGO', 'DESCRIPCION', 'DESDE', 'HASTA', 'SUBTOTAL$'])
                        
                        # 🔹 SERVICIOS DE ESTA CATEGORÍA
                        subtotal_categoria = 0
                        for servicio in servicios:
                            ws.append([
                                servicio['CODIGO'],
                                servicio['DESCRIPCION'],
                                servicio['DESDE'],  # ⬅️ Puede estar vacío
                                servicio['HASTA'],  # ⬅️ Puede estar vacío
                                servicio['SUBTOTAL$']
                            ])
                            
                            # Calcular subtotales
                            valor_str = servicio['SUBTOTAL$'].replace('$', '').replace(',', '')
                            try:
                                subtotal_categoria += float(valor_str)
                                total_general += float(valor_str)
                            except ValueError:
                                continue
                        
                        # 🔹 SUBTOTAL DE CATEGORÍA
                        nombre_corto = categoria.split()[0] if categoria.split() else categoria
                        ws.append(['', f'SUBTOTAL {nombre_corto}', '', '', f"${subtotal_categoria:,.2f}"])
                        
                        # 🔹 ESPACIO ENTRE CATEGORÍAS
                        ws.append(['', '', '', '', ''])
                
                # 🔷 SECCIÓN 3: TOTAL GENERAL
                ws.append(['', 'TOTAL GENERAL', '', '', f"${total_general:,.2f}"])
                
                # 🎨 APLICAR ESTILOS MEJORADOS
                
                # Estilo para el RESUMEN
                for row in range(1, 5):
                    for cell in ws[row]:
                        cell.font = Font(bold=True)
                        if row == 1:
                            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                            cell.font = Font(bold=True, color="FFFFFF", size=14)
                            cell.alignment = Alignment(horizontal='center')
                
                # Aplicar estilos a categorías y servicios
                fila_actual = 7  # Después del resumen y espacios
                
                # Recorrer en el mismo orden que agregamos las categorías
                categorias_para_estilos = []
                
                # Primero las categorías ordenadas
                for categoria_ordenada in orden_categorias:
                    if categoria_ordenada in servicios_por_categoria and servicios_por_categoria[categoria_ordenada]:
                        categorias_para_estilos.append(categoria_ordenada)
                
                # Luego las categorías no ordenadas
                for categoria in servicios_por_categoria.keys():
                    if categoria not in orden_categorias and servicios_por_categoria[categoria]:
                        categorias_para_estilos.append(categoria)
                
                for categoria in categorias_para_estilos:
                    servicios = servicios_por_categoria[categoria]
                    if servicios:
                        # Estilo para encabezado de categoría
                        for cell in ws[fila_actual]:
                            cell.font = Font(bold=True, size=12, color="FFFFFF")
                            cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
                        fila_actual += 1
                        
                        # Estilo para encabezados de columnas
                        for cell in ws[fila_actual]:
                            cell.font = Font(bold=True, color="FFFFFF")
                            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                            cell.alignment = Alignment(horizontal='center')
                        fila_actual += 1
                        
                        # Saltar filas de servicios
                        fila_actual += len(servicios)
                        
                        # Estilo para subtotal de categoría
                        for cell in ws[fila_actual]:
                            cell.font = Font(bold=True)
                            cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
                        fila_actual += 2  # +1 para subtotal, +1 para el espacio
                
                # Estilo para TOTAL GENERAL
                for cell in ws[ws.max_row]:
                    cell.font = Font(bold=True, size=12)
                    cell.fill = PatternFill(start_color="FFCC99", end_color="FFCC99", fill_type="solid")
                
                # Ajustar ancho de columnas
                column_widths = {'A': 15, 'B': 60, 'C': 12, 'D': 12, 'E': 15}
                for col, width in column_widths.items():
                    ws.column_dimensions[col].width = width
                
                wb.save(excel_path)
                
                flash(f'✅ Factura procesada: {len(servicios_por_categoria)} categorías con {sum(len(s) for s in servicios_por_categoria.values())} servicios', 'success')
                return send_file(excel_path, as_attachment=True)
            else:
                flash('⚠️ No se encontraron datos válidos en el PDF', 'error')

    return render_template("upload_pdf.html")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)