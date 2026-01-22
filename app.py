"""
Sistema de Gestión de Pedidos - La Vega
Procesa exportaciones de Shopify y genera listas de compras y armado.
Diseñado e implementado por Flipit.media
"""

from fastapi import FastAPI, UploadFile, File, Request, Form, HTTPException
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import csv
import io
import re
from datetime import datetime, date, timedelta
from typing import Optional
import json
import os
from pathlib import Path

# Para generar Excel
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

# Base de datos SQLite
import sqlite3

app = FastAPI(title="Sistema Gestión La Vega")

# Configurar archivos estáticos y templates
BASE_DIR = Path(__file__).resolve().parent
app.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")
templates = Jinja2Templates(directory=BASE_DIR / "templates")

# Directorio para archivos generados
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

DB_PATH = BASE_DIR / "vega.db"


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Inicializa la base de datos con las tablas necesarias."""
    conn = get_db()
    cursor = conn.cursor()
    
    # Tabla de categorías
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS categorias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT UNIQUE NOT NULL,
            orden INTEGER DEFAULT 0
        )
    ''')
    
    # Tabla de mapeo producto -> categoría
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS producto_categoria (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            producto TEXT UNIQUE NOT NULL,
            categoria_id INTEGER,
            FOREIGN KEY (categoria_id) REFERENCES categorias(id)
        )
    ''')
    
    # Tabla de pedidos
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS pedidos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_number TEXT UNIQUE NOT NULL,
            email TEXT,
            comuna TEXT,
            fecha_entrega DATE,
            fecha_original DATE,
            direccion TEXT,
            telefono TEXT,
            nombre_cliente TEXT,
            total REAL,
            discount_code TEXT,
            created_at TIMESTAMP,
            imported_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            status TEXT DEFAULT 'pendiente',
            completed_at TIMESTAMP
        )
    ''')
    
    # Agregar columna completed_at si no existe (para DBs existentes)
    try:
        cursor.execute("ALTER TABLE pedidos ADD COLUMN completed_at TIMESTAMP")
    except:
        pass  # Columna ya existe
    
    # Agregar columna discount_code si no existe (para DBs existentes)
    try:
        cursor.execute("ALTER TABLE pedidos ADD COLUMN discount_code TEXT")
    except:
        pass  # Columna ya existe
    
    # Tabla de líneas de pedido
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS lineas_pedido (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            pedido_id INTEGER,
            producto TEXT NOT NULL,
            cantidad INTEGER NOT NULL,
            precio REAL,
            sku TEXT,
            FOREIGN KEY (pedido_id) REFERENCES pedidos(id)
        )
    ''')
    
    # Tabla de configuración
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS configuracion (
            clave TEXT PRIMARY KEY,
            valor TEXT
        )
    ''')
    
    # Insertar categorías por defecto
    categorias_default = [
        ('Frutas', 1),
        ('Verduras', 2),
        ('Congelados', 3),
        ('Abarrotes', 4),
        ('Lácteos', 5),
        ('Carnes', 6),
        ('Otros', 99)
    ]
    
    for nombre, orden in categorias_default:
        cursor.execute('INSERT OR IGNORE INTO categorias (nombre, orden) VALUES (?, ?)', (nombre, orden))
    
    # Configuración por defecto
    config_default = [
        ('backup_email', ''),
        ('backup_frecuencia_dias', '3'),
        ('backup_hora', '08:00'),
        ('ultimo_backup', ''),
    ]
    
    for clave, valor in config_default:
        cursor.execute('INSERT OR IGNORE INTO configuracion (clave, valor) VALUES (?, ?)', (clave, valor))
    
    conn.commit()
    conn.close()


# Inicializar DB al arrancar
init_db()


def parse_note_attributes(note_attrs: str) -> dict:
    """Extrae comuna y fecha de entrega de los note attributes."""
    result = {'comuna': None, 'fecha_entrega': None}
    
    if not note_attrs:
        return result
    
    # Buscar comuna
    comuna_match = re.search(r'Comuna de Entrega:\s*([^\n]+)', note_attrs)
    if comuna_match:
        result['comuna'] = comuna_match.group(1).strip()
    
    # Buscar fecha
    fecha_match = re.search(r'Fecha de Entrega:\s*(\d{4}-\d{2}-\d{2})', note_attrs)
    if fecha_match:
        result['fecha_entrega'] = fecha_match.group(1)
    
    return result


def parse_shopify_csv(content: str) -> list:
    """Parsea el CSV de Shopify y agrupa por pedido."""
    reader = csv.DictReader(io.StringIO(content))
    
    orders = {}
    
    for row in reader:
        order_number = row.get('Name', '')
        if not order_number:
            continue
            
        if order_number not in orders:
            note_attrs = parse_note_attributes(row.get('Note Attributes', ''))
            
            created_at = None
            if row.get('Created at'):
                try:
                    created_at = datetime.strptime(
                        row['Created at'].split(' -')[0].split(' +')[0], 
                        '%Y-%m-%d %H:%M:%S'
                    )
                except:
                    pass
            
            orders[order_number] = {
                'order_number': order_number,
                'email': row.get('Email', ''),
                'comuna': note_attrs['comuna'],
                'fecha_entrega': note_attrs['fecha_entrega'],
                'nombre_cliente': row.get('Shipping Name', '') or row.get('Billing Name', ''),
                'direccion': row.get('Shipping Address1', ''),
                'telefono': row.get('Phone', '') or row.get('Shipping Phone', ''),
                'total': float(row.get('Total', 0) or 0),
                'discount_code': row.get('Discount Code', ''),
                'created_at': created_at,
                'items': []
            }
        
        if row.get('Lineitem name'):
            orders[order_number]['items'].append({
                'producto': row['Lineitem name'],
                'cantidad': int(row.get('Lineitem quantity', 1) or 1),
                'precio': float(row.get('Lineitem price', 0) or 0),
                'sku': row.get('Lineitem sku', '')
            })
    
    return list(orders.values())


def get_config(clave: str) -> str:
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT valor FROM configuracion WHERE clave = ?", (clave,))
    row = cursor.fetchone()
    conn.close()
    return row[0] if row else ''


def set_config(clave: str, valor: str):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("INSERT OR REPLACE INTO configuracion (clave, valor) VALUES (?, ?)", (clave, valor))
    conn.commit()
    conn.close()


# ============================================
# RUTAS PRINCIPALES
# ============================================

@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    """Página principal."""
    conn = get_db()
    cursor = conn.cursor()
    
    cursor.execute("SELECT COUNT(*) FROM pedidos WHERE status = 'pendiente'")
    pedidos_pendientes = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM pedidos WHERE status = 'postergado'")
    pedidos_postergados = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(DISTINCT fecha_entrega) FROM pedidos WHERE status IN ('pendiente', 'postergado')")
    fechas_pendientes = cursor.fetchone()[0]
    
    hoy = date.today().isoformat()
    cursor.execute("SELECT COUNT(*) FROM pedidos WHERE fecha_entrega = ? AND status IN ('pendiente', 'postergado')", (hoy,))
    pedidos_hoy = cursor.fetchone()[0]
    
    cursor.execute('''
        SELECT COUNT(DISTINCT lp.producto) 
        FROM lineas_pedido lp
        LEFT JOIN producto_categoria pc ON lp.producto = pc.producto
        WHERE pc.id IS NULL
    ''')
    sin_categoria = cursor.fetchone()[0]
    
    conn.close()
    
    return templates.TemplateResponse("index.html", {
        "request": request,
        "pedidos_pendientes": pedidos_pendientes,
        "pedidos_postergados": pedidos_postergados,
        "fechas_pendientes": fechas_pendientes,
        "pedidos_hoy": pedidos_hoy,
        "sin_categoria": sin_categoria,
        "fecha_hoy": hoy
    })


@app.post("/upload")
async def upload_csv(file: UploadFile = File(...)):
    """Sube y procesa un CSV de Shopify."""
    if not file.filename.endswith('.csv'):
        raise HTTPException(400, "El archivo debe ser CSV")
    
    content = await file.read()
    content = content.decode('utf-8-sig')
    
    orders = parse_shopify_csv(content)
    
    conn = get_db()
    cursor = conn.cursor()
    
    nuevos = 0
    duplicados = 0
    sin_fecha = 0
    
    for order in orders:
        cursor.execute("SELECT id FROM pedidos WHERE order_number = ?", (order['order_number'],))
        existing = cursor.fetchone()
        
        if existing:
            duplicados += 1
            continue
        
        if not order['fecha_entrega']:
            sin_fecha += 1
            continue
        
        cursor.execute('''
            INSERT INTO pedidos (order_number, email, comuna, fecha_entrega, fecha_original, direccion, telefono, nombre_cliente, total, discount_code, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            order['order_number'],
            order['email'],
            order['comuna'],
            order['fecha_entrega'],
            order['fecha_entrega'],
            order['direccion'],
            order['telefono'],
            order['nombre_cliente'],
            order['total'],
            order.get('discount_code', ''),
            order['created_at']
        ))
        
        pedido_id = cursor.lastrowid
        
        for item in order['items']:
            cursor.execute('''
                INSERT INTO lineas_pedido (pedido_id, producto, cantidad, precio, sku)
                VALUES (?, ?, ?, ?, ?)
            ''', (pedido_id, item['producto'], item['cantidad'], item['precio'], item['sku']))
        
        nuevos += 1
    
    conn.commit()
    conn.close()
    
    return {
        "success": True,
        "nuevos": nuevos,
        "duplicados": duplicados,
        "sin_fecha": sin_fecha,
        "total": len(orders)
    }


@app.get("/api/categorias")
async def get_categorias():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT id, nombre, orden FROM categorias ORDER BY orden")
    categorias = [dict(row) for row in cursor.fetchall()]
    conn.close()
    return categorias


@app.post("/api/categorias")
async def create_categoria(nombre: str = Form(...)):
    conn = get_db()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT MAX(orden) FROM categorias")
        max_orden = cursor.fetchone()[0] or 0
        cursor.execute("INSERT INTO categorias (nombre, orden) VALUES (?, ?)", (nombre, max_orden + 1))
        conn.commit()
        return {"success": True, "id": cursor.lastrowid}
    except sqlite3.IntegrityError:
        raise HTTPException(400, "La categoría ya existe")
    finally:
        conn.close()


@app.get("/api/productos-sin-categoria")
async def get_productos_sin_categoria():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''
        SELECT DISTINCT lp.producto
        FROM lineas_pedido lp
        LEFT JOIN producto_categoria pc ON lp.producto = pc.producto
        WHERE pc.id IS NULL
        ORDER BY lp.producto
    ''')
    productos = [row[0] for row in cursor.fetchall()]
    conn.close()
    return productos


@app.post("/api/asignar-categoria")
async def asignar_categoria(producto: str = Form(...), categoria_id: int = Form(...)):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('INSERT OR REPLACE INTO producto_categoria (producto, categoria_id) VALUES (?, ?)', (producto, categoria_id))
    conn.commit()
    conn.close()
    return {"success": True}


@app.get("/api/pedidos")
async def get_pedidos(fecha: Optional[str] = None, status: Optional[str] = None):
    conn = get_db()
    cursor = conn.cursor()
    
    query = "SELECT * FROM pedidos WHERE 1=1"
    params = []
    
    if fecha:
        query += " AND fecha_entrega = ?"
        params.append(fecha)
    
    if status:
        if status == 'activo':
            query += " AND status IN ('pendiente', 'postergado')"
        else:
            query += " AND status = ?"
            params.append(status)
    
    query += " ORDER BY fecha_entrega, order_number"
    
    cursor.execute(query, params)
    pedidos = [dict(row) for row in cursor.fetchall()]
    
    for pedido in pedidos:
        cursor.execute("SELECT * FROM lineas_pedido WHERE pedido_id = ?", (pedido['id'],))
        pedido['items'] = [dict(row) for row in cursor.fetchall()]
    
    conn.close()
    return pedidos


@app.get("/api/fechas-pendientes")
async def get_fechas_pendientes():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''
        SELECT fecha_entrega, COUNT(*) as cantidad,
               SUM(CASE WHEN status = 'postergado' THEN 1 ELSE 0 END) as postergados
        FROM pedidos 
        WHERE status IN ('pendiente', 'postergado')
        GROUP BY fecha_entrega
        ORDER BY fecha_entrega
    ''')
    fechas = [{"fecha": row[0], "cantidad": row[1], "postergados": row[2]} for row in cursor.fetchall()]
    conn.close()
    return fechas


@app.get("/api/lista-compras/{fecha}")
async def get_lista_compras(fecha: str):
    conn = get_db()
    cursor = conn.cursor()
    
    cursor.execute('''
        SELECT 
            lp.producto,
            SUM(lp.cantidad) as cantidad_total,
            COALESCE(c.nombre, 'Sin Categoría') as categoria,
            COALESCE(c.orden, 999) as categoria_orden
        FROM lineas_pedido lp
        JOIN pedidos p ON lp.pedido_id = p.id
        LEFT JOIN producto_categoria pc ON lp.producto = pc.producto
        LEFT JOIN categorias c ON pc.categoria_id = c.id
        WHERE p.fecha_entrega = ? AND p.status IN ('pendiente', 'postergado')
        GROUP BY lp.producto
        ORDER BY categoria_orden, c.nombre, lp.producto
    ''', (fecha,))
    
    items = [dict(row) for row in cursor.fetchall()]
    conn.close()
    
    por_categoria = {}
    for item in items:
        cat = item['categoria']
        if cat not in por_categoria:
            por_categoria[cat] = []
        por_categoria[cat].append({
            'producto': item['producto'],
            'cantidad': item['cantidad_total']
        })
    
    return por_categoria


@app.get("/descargar/lista-compras/{fecha}")
async def descargar_lista_compras(fecha: str):
    """Genera lista de compras con columna TOTAL y una columna por cada pedido."""
    conn = get_db()
    cursor = conn.cursor()
    
    # Obtener todos los pedidos de la fecha
    cursor.execute('''
        SELECT id, order_number, nombre_cliente
        FROM pedidos 
        WHERE fecha_entrega = ? AND status IN ('pendiente', 'postergado')
        ORDER BY order_number
    ''', (fecha,))
    pedidos = [dict(row) for row in cursor.fetchall()]
    
    if not pedidos:
        conn.close()
        raise HTTPException(404, "No hay pedidos para esta fecha")
    
    # Obtener todos los productos únicos con sus categorías
    cursor.execute('''
        SELECT DISTINCT
            lp.producto,
            COALESCE(c.nombre, 'Sin Categoría') as categoria,
            COALESCE(c.orden, 999) as categoria_orden
        FROM lineas_pedido lp
        JOIN pedidos p ON lp.pedido_id = p.id
        LEFT JOIN producto_categoria pc ON lp.producto = pc.producto
        LEFT JOIN categorias c ON pc.categoria_id = c.id
        WHERE p.fecha_entrega = ? AND p.status IN ('pendiente', 'postergado')
        ORDER BY categoria_orden, categoria, lp.producto
    ''', (fecha,))
    productos_info = [dict(row) for row in cursor.fetchall()]
    
    # Crear diccionario de cantidades por producto y pedido
    cantidades = {}  # {producto: {pedido_id: cantidad, 'total': total}}
    
    for prod_info in productos_info:
        prod = prod_info['producto']
        cantidades[prod] = {'categoria': prod_info['categoria'], 'total': 0}
        for pedido in pedidos:
            cantidades[prod][pedido['id']] = 0
    
    # Llenar cantidades
    cursor.execute('''
        SELECT lp.producto, lp.pedido_id, SUM(lp.cantidad) as cantidad
        FROM lineas_pedido lp
        JOIN pedidos p ON lp.pedido_id = p.id
        WHERE p.fecha_entrega = ? AND p.status IN ('pendiente', 'postergado')
        GROUP BY lp.producto, lp.pedido_id
    ''', (fecha,))
    
    for row in cursor.fetchall():
        prod, pedido_id, cant = row
        if prod in cantidades:
            cantidades[prod][pedido_id] = cant
            cantidades[prod]['total'] += cant
    
    conn.close()
    
    # Crear Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Lista de Compras"
    
    # Estilos
    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    total_fill = PatternFill(start_color="40916C", end_color="40916C", fill_type="solid")
    total_font = Font(bold=True, color="FFFFFF", size=11)
    cat_fill = PatternFill(start_color="D8F3DC", end_color="D8F3DC", fill_type="solid")
    cat_font = Font(bold=True, size=10, color="1B4332")
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Título
    num_cols = 3 + len(pedidos)  # Producto, TOTAL, ✓, + columnas de pedidos
    ws.merge_cells(f'A1:{get_column_letter(num_cols)}1')
    ws['A1'] = f"🥬 Lista de Compras - {fecha}"
    ws['A1'].font = Font(bold=True, size=16, color="1B4332")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    ws['A2'] = f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')} | {len(pedidos)} pedidos"
    ws['A2'].font = Font(italic=True, color="666666")
    
    # Headers
    row = 4
    ws[f'A{row}'] = "Producto"
    ws[f'B{row}'] = "TOTAL"
    ws[f'C{row}'] = "✓"
    
    # Aplicar estilos a headers fijos
    ws[f'A{row}'].font = header_font
    ws[f'A{row}'].fill = header_fill
    ws[f'A{row}'].border = border
    ws[f'B{row}'].font = total_font
    ws[f'B{row}'].fill = total_fill
    ws[f'B{row}'].border = border
    ws[f'B{row}'].alignment = Alignment(horizontal='center')
    ws[f'C{row}'].font = header_font
    ws[f'C{row}'].fill = header_fill
    ws[f'C{row}'].border = border
    ws[f'C{row}'].alignment = Alignment(horizontal='center')
    
    # Headers de pedidos
    for i, pedido in enumerate(pedidos):
        col = get_column_letter(4 + i)
        # Mostrar número de orden y nombre corto
        nombre_corto = (pedido['nombre_cliente'] or 'S/N')[:10]
        ws[f'{col}{row}'] = f"{pedido['order_number']}\n{nombre_corto}"
        ws[f'{col}{row}'].font = header_font
        ws[f'{col}{row}'].fill = header_fill
        ws[f'{col}{row}'].border = border
        ws[f'{col}{row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    ws.row_dimensions[row].height = 35
    row += 1
    
    # Datos agrupados por categoría
    categoria_actual = None
    for prod_info in productos_info:
        prod = prod_info['producto']
        cat = prod_info['categoria']
        datos = cantidades[prod]
        
        # Fila de categoría
        if cat != categoria_actual:
            categoria_actual = cat
            ws.merge_cells(f'A{row}:{get_column_letter(num_cols)}{row}')
            ws[f'A{row}'] = f"📦 {cat}"
            ws[f'A{row}'].font = cat_font
            ws[f'A{row}'].fill = cat_fill
            ws[f'A{row}'].border = border
            ws.row_dimensions[row].height = 22
            row += 1
        
        # Fila de producto
        ws[f'A{row}'] = prod
        ws[f'B{row}'] = datos['total']
        ws[f'C{row}'] = "☐"
        
        ws[f'A{row}'].border = border
        ws[f'B{row}'].border = border
        ws[f'B{row}'].font = Font(bold=True)
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
        ws[f'C{row}'].border = border
        ws[f'C{row}'].alignment = Alignment(horizontal='center')
        ws[f'C{row}'].font = Font(size=14)
        
        # Cantidades por pedido
        for i, pedido in enumerate(pedidos):
            col = get_column_letter(4 + i)
            cant = datos.get(pedido['id'], 0)
            ws[f'{col}{row}'] = cant if cant > 0 else ""
            ws[f'{col}{row}'].border = border
            ws[f'{col}{row}'].alignment = Alignment(horizontal='center')
            if cant > 0:
                ws[f'{col}{row}'].font = Font(color="40916C")
        
        row += 1
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 40
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 5
    for i in range(len(pedidos)):
        ws.column_dimensions[get_column_letter(4 + i)].width = 12
    
    # Congelar encabezados
    ws.freeze_panes = 'A5'
    
    filename = f"lista_compras_{fecha}.xlsx"
    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    
    return FileResponse(filepath, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/descargar/pedidos-armado/{fecha}")
async def descargar_pedidos_armado(fecha: str):
    """Genera hoja de armado con UN PEDIDO POR PÁGINA para imprimir y adjuntar."""
    pedidos = await get_pedidos(fecha=fecha, status='activo')
    
    if not pedidos:
        raise HTTPException(404, "No hay pedidos para esta fecha")
    
    wb = Workbook()
    # Eliminar hoja por defecto
    wb.remove(wb.active)
    
    # Estilos
    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    title_font = Font(bold=True, size=20, color="1B4332")
    subtitle_font = Font(size=12, color="40916C")
    info_font = Font(size=11, color="666666")
    product_font = Font(size=12)
    qty_font = Font(bold=True, size=14, color="1B4332")
    check_font = Font(size=18)
    postergado_fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    thick_border = Border(
        left=Side(style='medium', color='1B4332'),
        right=Side(style='medium', color='1B4332'),
        top=Side(style='medium', color='1B4332'),
        bottom=Side(style='medium', color='1B4332')
    )
    
    for idx, pedido in enumerate(pedidos, 1):
        # Crear hoja para este pedido
        sheet_name = f"{pedido['order_number']}"[:31]  # Excel limita a 31 caracteres
        ws = wb.create_sheet(title=sheet_name)
        
        # Configurar página para impresión
        ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.5, bottom=0.5)
        ws.print_options.horizontalCentered = True
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        
        # === ENCABEZADO DEL PEDIDO ===
        row = 1
        
        # Número de pedido grande
        ws.merge_cells('A1:C1')
        ws['A1'] = f"📦 {pedido['order_number']}"
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 40
        row += 1
        
        # Estado si es postergado
        if pedido['status'] == 'postergado':
            ws.merge_cells(f'A{row}:C{row}')
            ws[f'A{row}'] = "⏳ PEDIDO POSTERGADO"
            ws[f'A{row}'].font = Font(bold=True, size=11, color="E65100")
            ws[f'A{row}'].fill = postergado_fill
            ws[f'A{row}'].alignment = Alignment(horizontal='center')
            row += 1
        
        # Fecha
        ws.merge_cells(f'A{row}:C{row}')
        ws[f'A{row}'] = f"Fecha de entrega: {fecha}"
        ws[f'A{row}'].font = subtitle_font
        ws[f'A{row}'].alignment = Alignment(horizontal='center')
        ws.row_dimensions[row].height = 25
        row += 2
        
        # Info del cliente
        ws.merge_cells(f'A{row}:C{row}')
        ws[f'A{row}'] = f"👤 {pedido['nombre_cliente'] or 'Sin nombre'}"
        ws[f'A{row}'].font = Font(bold=True, size=14, color="1B4332")
        row += 1
        
        if pedido['direccion']:
            ws.merge_cells(f'A{row}:C{row}')
            ws[f'A{row}'] = f"📍 {pedido['direccion']}"
            ws[f'A{row}'].font = info_font
            row += 1
        
        if pedido['comuna']:
            ws.merge_cells(f'A{row}:C{row}')
            ws[f'A{row}'] = f"🏘️ {pedido['comuna']}"
            ws[f'A{row}'].font = info_font
            row += 1
        
        if pedido['telefono']:
            ws.merge_cells(f'A{row}:C{row}')
            ws[f'A{row}'] = f"📞 {pedido['telefono']}"
            ws[f'A{row}'].font = info_font
            row += 1
        
        row += 1  # Espacio
        
        # === TABLA DE PRODUCTOS ===
        # Headers
        ws[f'A{row}'] = "Producto"
        ws[f'B{row}'] = "Cant."
        ws[f'C{row}'] = "✓"
        for col in ['A', 'B', 'C']:
            ws[f'{col}{row}'].font = header_font
            ws[f'{col}{row}'].fill = header_fill
            ws[f'{col}{row}'].border = border
            ws[f'{col}{row}'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[row].height = 28
        row += 1
        
        # Productos
        for item in pedido['items']:
            ws[f'A{row}'] = item['producto']
            ws[f'A{row}'].font = product_font
            ws[f'A{row}'].border = border
            ws[f'A{row}'].alignment = Alignment(vertical='center')
            
            ws[f'B{row}'] = item['cantidad']
            ws[f'B{row}'].font = qty_font
            ws[f'B{row}'].border = border
            ws[f'B{row}'].alignment = Alignment(horizontal='center', vertical='center')
            
            ws[f'C{row}'] = "☐"
            ws[f'C{row}'].font = check_font
            ws[f'C{row}'].border = border
            ws[f'C{row}'].alignment = Alignment(horizontal='center', vertical='center')
            
            ws.row_dimensions[row].height = 28
            row += 1
        
        row += 1
        
        # === PIE DE PÁGINA ===
        ws.merge_cells(f'A{row}:C{row}')
        ws[f'A{row}'] = f"Total: {len(pedido['items'])} productos | Pedido {idx} de {len(pedidos)}"
        ws[f'A{row}'].font = Font(italic=True, size=10, color="999999")
        ws[f'A{row}'].alignment = Alignment(horizontal='center')
        row += 2
        
        # Línea para firma/verificación
        ws.merge_cells(f'A{row}:C{row}')
        ws[f'A{row}'] = "Armado por: ________________    Verificado: ☐"
        ws[f'A{row}'].font = Font(size=11, color="666666")
        ws[f'A{row}'].alignment = Alignment(horizontal='center')
        
        # Ajustar anchos de columna
        ws.column_dimensions['A'].width = 45
        ws.column_dimensions['B'].width = 10
        ws.column_dimensions['C'].width = 8
    
    # Crear hoja resumen al inicio
    ws_resumen = wb.create_sheet(title="📋 Resumen", index=0)
    ws_resumen['A1'] = f"📦 Resumen de Armado - {fecha}"
    ws_resumen['A1'].font = Font(bold=True, size=16, color="1B4332")
    ws_resumen.merge_cells('A1:D1')
    ws_resumen.row_dimensions[1].height = 30
    
    ws_resumen['A2'] = f"Total: {len(pedidos)} pedidos | Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws_resumen['A2'].font = Font(italic=True, color="666666")
    
    # Headers resumen
    headers = ['#', 'Pedido', 'Cliente', 'Comuna', 'Items', '✓']
    for i, h in enumerate(headers):
        col = get_column_letter(i + 1)
        ws_resumen[f'{col}4'] = h
        ws_resumen[f'{col}4'].font = header_font
        ws_resumen[f'{col}4'].fill = header_fill
        ws_resumen[f'{col}4'].border = border
    
    for idx, pedido in enumerate(pedidos, 1):
        row = 4 + idx
        ws_resumen[f'A{row}'] = idx
        ws_resumen[f'B{row}'] = pedido['order_number']
        ws_resumen[f'C{row}'] = pedido['nombre_cliente'] or 'S/N'
        ws_resumen[f'D{row}'] = pedido['comuna'] or 'S/C'
        ws_resumen[f'E{row}'] = len(pedido['items'])
        ws_resumen[f'F{row}'] = "☐"
        for col in ['A', 'B', 'C', 'D', 'E', 'F']:
            ws_resumen[f'{col}{row}'].border = border
            ws_resumen[f'{col}{row}'].alignment = Alignment(horizontal='center' if col in ['A', 'E', 'F'] else 'left')
    
    ws_resumen.column_dimensions['A'].width = 5
    ws_resumen.column_dimensions['B'].width = 12
    ws_resumen.column_dimensions['C'].width = 25
    ws_resumen.column_dimensions['D'].width = 18
    ws_resumen.column_dimensions['E'].width = 8
    ws_resumen.column_dimensions['F'].width = 5
    
    filename = f"pedidos_armado_{fecha}.xlsx"
    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    
    return FileResponse(filepath, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.post("/api/pedidos/{pedido_id}/completar")
async def completar_pedido(pedido_id: int):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE pedidos 
        SET status = 'completado', 
            completed_at = CURRENT_TIMESTAMP 
        WHERE id = ?
    """, (pedido_id,))
    conn.commit()
    conn.close()
    return {"success": True}


@app.post("/api/pedidos/{pedido_id}/reactivar")
async def reactivar_pedido(pedido_id: int):
    """Deshace el completado de un pedido, volviéndolo a pendiente."""
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE pedidos 
        SET status = 'pendiente', 
            completed_at = NULL 
        WHERE id = ?
    """, (pedido_id,))
    conn.commit()
    conn.close()
    return {"success": True}


@app.get("/api/pedidos-completados")
async def get_pedidos_completados(limit: int = 50):
    """Obtiene los últimos pedidos completados."""
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, order_number, nombre_cliente, comuna, fecha_entrega, completed_at, total
        FROM pedidos 
        WHERE status = 'completado'
        ORDER BY completed_at DESC
        LIMIT ?
    """, (limit,))
    pedidos = [dict(row) for row in cursor.fetchall()]
    conn.close()
    return pedidos


@app.post("/api/auto-completar-pasados")
async def auto_completar_pasados():
    """Auto-completa pedidos con fecha de entrega pasada."""
    conn = get_db()
    cursor = conn.cursor()
    hoy = date.today().isoformat()
    
    # Contar cuántos se van a completar
    cursor.execute("""
        SELECT COUNT(*) FROM pedidos 
        WHERE fecha_entrega < ? AND status = 'pendiente'
    """, (hoy,))
    cantidad = cursor.fetchone()[0]
    
    if cantidad > 0:
        cursor.execute("""
            UPDATE pedidos 
            SET status = 'completado', 
                completed_at = CURRENT_TIMESTAMP 
            WHERE fecha_entrega < ? AND status = 'pendiente'
        """, (hoy,))
        conn.commit()
    
    conn.close()
    return {"success": True, "completados": cantidad}


@app.get("/api/pedidos-pasados-pendientes")
async def get_pedidos_pasados_pendientes():
    """Obtiene pedidos con fecha pasada que aún están pendientes."""
    conn = get_db()
    cursor = conn.cursor()
    hoy = date.today().isoformat()
    cursor.execute("""
        SELECT COUNT(*) FROM pedidos 
        WHERE fecha_entrega < ? AND status = 'pendiente'
    """, (hoy,))
    cantidad = cursor.fetchone()[0]
    conn.close()
    return {"cantidad": cantidad}


@app.post("/api/pedidos/{pedido_id}/postergar")
async def postergar_pedido(pedido_id: int, nueva_fecha: str = Form(...)):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("UPDATE pedidos SET fecha_entrega = ?, status = 'postergado' WHERE id = ?", (nueva_fecha, pedido_id))
    conn.commit()
    conn.close()
    return {"success": True}


@app.delete("/api/pedidos/{pedido_id}")
async def eliminar_pedido(pedido_id: int):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM lineas_pedido WHERE pedido_id = ?", (pedido_id,))
    cursor.execute("DELETE FROM pedidos WHERE id = ?", (pedido_id,))
    conn.commit()
    conn.close()
    return {"success": True}


# ============================================
# BACKUP
# ============================================

def generar_backup_excel() -> Path:
    conn = get_db()
    cursor = conn.cursor()
    
    wb = Workbook()
    
    # Hoja Pedidos
    ws = wb.active
    ws.title = "Pedidos"
    headers = ['ID', 'Número', 'Email', 'Comuna', 'Fecha Entrega', 'Fecha Original', 'Dirección', 'Teléfono', 'Cliente', 'Total', 'Creado', 'Importado', 'Estado']
    ws.append(headers)
    header_fill = PatternFill(start_color="2E5C46", end_color="2E5C46", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for col in range(1, len(headers) + 1):
        ws.cell(row=1, column=col).fill = header_fill
        ws.cell(row=1, column=col).font = header_font
    cursor.execute("SELECT * FROM pedidos")
    for row in cursor.fetchall():
        ws.append(list(row))
    
    # Hoja Líneas
    ws2 = wb.create_sheet("Lineas")
    ws2.append(['ID', 'Pedido ID', 'Producto', 'Cantidad', 'Precio', 'SKU'])
    for col in range(1, 7):
        ws2.cell(row=1, column=col).fill = header_fill
        ws2.cell(row=1, column=col).font = header_font
    cursor.execute("SELECT * FROM lineas_pedido")
    for row in cursor.fetchall():
        ws2.append(list(row))
    
    # Hoja Categorías
    ws3 = wb.create_sheet("Categorias")
    ws3.append(['ID', 'Nombre', 'Orden'])
    for col in range(1, 4):
        ws3.cell(row=1, column=col).fill = header_fill
        ws3.cell(row=1, column=col).font = header_font
    cursor.execute("SELECT * FROM categorias")
    for row in cursor.fetchall():
        ws3.append(list(row))
    
    # Hoja Producto-Categoría
    ws4 = wb.create_sheet("ProductoCategoria")
    ws4.append(['ID', 'Producto', 'Categoria ID'])
    for col in range(1, 4):
        ws4.cell(row=1, column=col).fill = header_fill
        ws4.cell(row=1, column=col).font = header_font
    cursor.execute("SELECT * FROM producto_categoria")
    for row in cursor.fetchall():
        ws4.append(list(row))
    
    conn.close()
    
    fecha_str = datetime.now().strftime("%Y-%m-%d_%H%M")
    filename = f"backup_vega_{fecha_str}.xlsx"
    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    
    return filepath


@app.get("/descargar/backup")
async def descargar_backup():
    filepath = generar_backup_excel()
    return FileResponse(filepath, filename=filepath.name, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.post("/api/backup/restaurar")
async def restaurar_backup(file: UploadFile = File(...), auto_completar: bool = Form(True)):
    if not file.filename.endswith('.xlsx'):
        raise HTTPException(400, "Debe ser archivo Excel (.xlsx)")
    
    temp_path = OUTPUT_DIR / f"temp_{datetime.now().timestamp()}.xlsx"
    content = await file.read()
    with open(temp_path, 'wb') as f:
        f.write(content)
    
    try:
        wb = load_workbook(temp_path)
        conn = get_db()
        cursor = conn.cursor()
        
        stats = {'pedidos': 0, 'lineas': 0, 'auto_completados': 0}
        hoy = date.today().isoformat()
        
        # Restaurar pedidos
        if "Pedidos" in wb.sheetnames:
            ws = wb["Pedidos"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] and row[1]:
                    status = row[12] if row[12] else 'pendiente'
                    fecha = str(row[4]) if row[4] else None
                    
                    if auto_completar and fecha and fecha < hoy and status == 'pendiente':
                        status = 'completado'
                        stats['auto_completados'] += 1
                    
                    cursor.execute('''
                        INSERT OR REPLACE INTO pedidos 
                        (id, order_number, email, comuna, fecha_entrega, fecha_original, direccion, telefono, nombre_cliente, total, created_at, imported_at, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (row[0], row[1], row[2], row[3], fecha, row[5], row[6], row[7], row[8], row[9], row[10], row[11], status))
                    stats['pedidos'] += 1
        
        # Restaurar líneas
        if "Lineas" in wb.sheetnames:
            ws = wb["Lineas"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] and row[1]:
                    cursor.execute('INSERT OR REPLACE INTO lineas_pedido (id, pedido_id, producto, cantidad, precio, sku) VALUES (?, ?, ?, ?, ?, ?)', row)
                    stats['lineas'] += 1
        
        conn.commit()
        conn.close()
        
        return {"success": True, "estadisticas": stats}
    finally:
        if temp_path.exists():
            temp_path.unlink()


@app.get("/api/backup/config")
async def get_backup_config():
    return {
        "email": get_config('backup_email'),
        "frecuencia_dias": int(get_config('backup_frecuencia_dias') or 3),
        "hora": get_config('backup_hora'),
        "ultimo_backup": get_config('ultimo_backup')
    }


@app.post("/api/backup/config")
async def set_backup_config(email: str = Form(''), frecuencia_dias: int = Form(3), hora: str = Form('08:00')):
    set_config('backup_email', email)
    set_config('backup_frecuencia_dias', str(frecuencia_dias))
    set_config('backup_hora', hora)
    return {"success": True}


# ============================================
# REGISTRO DE VENTAS
# ============================================

@app.get("/api/ventas/resumen/{fecha}")
async def get_ventas_dia(fecha: str):
    """Obtiene el resumen de ventas para una fecha específica."""
    conn = get_db()
    cursor = conn.cursor()
    
    cursor.execute('''
        SELECT 
            order_number,
            nombre_cliente,
            email,
            discount_code,
            fecha_entrega,
            total,
            status
        FROM pedidos 
        WHERE fecha_entrega = ?
        ORDER BY order_number
    ''', (fecha,))
    
    pedidos = [dict(row) for row in cursor.fetchall()]
    
    # Calcular totales
    total_ventas = sum(p['total'] or 0 for p in pedidos)
    total_pedidos = len(pedidos)
    con_descuento = sum(1 for p in pedidos if p['discount_code'])
    
    conn.close()
    
    return {
        "fecha": fecha,
        "pedidos": pedidos,
        "resumen": {
            "total_pedidos": total_pedidos,
            "total_ventas": total_ventas,
            "con_descuento": con_descuento
        }
    }


@app.get("/api/ventas/mensual/{anio}/{mes}")
async def get_ventas_mensual(anio: int, mes: int):
    """Obtiene el resumen de ventas para un mes específico."""
    conn = get_db()
    cursor = conn.cursor()
    
    fecha_inicio = f"{anio}-{mes:02d}-01"
    if mes == 12:
        fecha_fin = f"{anio + 1}-01-01"
    else:
        fecha_fin = f"{anio}-{mes + 1:02d}-01"
    
    # Resumen por día
    cursor.execute('''
        SELECT 
            fecha_entrega,
            COUNT(*) as cantidad_pedidos,
            SUM(total) as total_dia
        FROM pedidos 
        WHERE fecha_entrega >= ? AND fecha_entrega < ?
        GROUP BY fecha_entrega
        ORDER BY fecha_entrega
    ''', (fecha_inicio, fecha_fin))
    
    por_dia = [dict(row) for row in cursor.fetchall()]
    
    # Totales del mes
    cursor.execute('''
        SELECT 
            COUNT(*) as total_pedidos,
            SUM(total) as total_ventas,
            SUM(CASE WHEN discount_code != '' AND discount_code IS NOT NULL THEN 1 ELSE 0 END) as con_descuento
        FROM pedidos 
        WHERE fecha_entrega >= ? AND fecha_entrega < ?
    ''', (fecha_inicio, fecha_fin))
    
    totales = dict(cursor.fetchone())
    
    conn.close()
    
    return {
        "anio": anio,
        "mes": mes,
        "por_dia": por_dia,
        "resumen": {
            "total_pedidos": totales['total_pedidos'] or 0,
            "total_ventas": totales['total_ventas'] or 0,
            "con_descuento": totales['con_descuento'] or 0
        }
    }


@app.get("/descargar/ventas/{fecha}")
async def descargar_ventas_dia(fecha: str):
    """Descarga el registro de ventas del día en Excel."""
    data = await get_ventas_dia(fecha)
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Ventas del Día"
    
    # Estilos
    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    total_fill = PatternFill(start_color="D8F3DC", end_color="D8F3DC", fill_type="solid")
    total_font = Font(bold=True, size=12, color="1B4332")
    money_format = '#,##0'
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Título
    ws.merge_cells('A1:F1')
    ws['A1'] = f"💰 Registro de Ventas - {fecha}"
    ws['A1'].font = Font(bold=True, size=16, color="1B4332")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    ws['A2'] = f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws['A2'].font = Font(italic=True, color="666666")
    
    # Resumen
    ws['A3'] = f"Total Pedidos: {data['resumen']['total_pedidos']} | Total Ventas: ${data['resumen']['total_ventas']:,.0f} | Con Descuento: {data['resumen']['con_descuento']}"
    ws['A3'].font = total_font
    ws['A3'].fill = total_fill
    ws.merge_cells('A3:F3')
    
    # Headers
    headers = ['N° Orden', 'Cliente', 'Email', 'Código Descuento', 'Total', 'Estado']
    for i, h in enumerate(headers):
        col = get_column_letter(i + 1)
        ws[f'{col}5'] = h
        ws[f'{col}5'].font = header_font
        ws[f'{col}5'].fill = header_fill
        ws[f'{col}5'].border = border
        ws[f'{col}5'].alignment = Alignment(horizontal='center')
    
    # Datos
    row = 6
    for pedido in data['pedidos']:
        ws[f'A{row}'] = pedido['order_number']
        ws[f'B{row}'] = pedido['nombre_cliente'] or 'S/N'
        ws[f'C{row}'] = pedido['email'] or ''
        ws[f'D{row}'] = pedido['discount_code'] or ''
        ws[f'E{row}'] = pedido['total'] or 0
        ws[f'E{row}'].number_format = money_format
        ws[f'F{row}'] = pedido['status']
        
        for col in ['A', 'B', 'C', 'D', 'E', 'F']:
            ws[f'{col}{row}'].border = border
        ws[f'E{row}'].alignment = Alignment(horizontal='right')
        row += 1
    
    # Total final
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "TOTAL DEL DÍA"
    ws[f'A{row}'].font = total_font
    ws[f'A{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'] = data['resumen']['total_ventas']
    ws[f'E{row}'].font = total_font
    ws[f'E{row}'].number_format = money_format
    ws[f'E{row}'].fill = total_fill
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 30
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 12
    
    filename = f"ventas_{fecha}.xlsx"
    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    
    return FileResponse(filepath, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/descargar/ventas-mensual/{anio}/{mes}")
async def descargar_ventas_mensual(anio: int, mes: int):
    """Descarga el registro de ventas mensual en Excel."""
    data = await get_ventas_mensual(anio, mes)
    
    meses_nombres = ['', 'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                     'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
    mes_nombre = meses_nombres[mes]
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Consolidado Mensual"
    
    # Estilos
    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    total_fill = PatternFill(start_color="D8F3DC", end_color="D8F3DC", fill_type="solid")
    total_font = Font(bold=True, size=12, color="1B4332")
    money_format = '#,##0'
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Título
    ws.merge_cells('A1:C1')
    ws['A1'] = f"📊 Consolidado de Ventas - {mes_nombre} {anio}"
    ws['A1'].font = Font(bold=True, size=16, color="1B4332")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    ws['A2'] = f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws['A2'].font = Font(italic=True, color="666666")
    
    # Resumen del mes
    ws['A3'] = f"Total Pedidos: {data['resumen']['total_pedidos']} | Total Ventas: ${data['resumen']['total_ventas']:,.0f}"
    ws['A3'].font = total_font
    ws['A3'].fill = total_fill
    ws.merge_cells('A3:C3')
    
    # Headers
    headers = ['Fecha', 'Pedidos', 'Total Día']
    for i, h in enumerate(headers):
        col = get_column_letter(i + 1)
        ws[f'{col}5'] = h
        ws[f'{col}5'].font = header_font
        ws[f'{col}5'].fill = header_fill
        ws[f'{col}5'].border = border
        ws[f'{col}5'].alignment = Alignment(horizontal='center')
    
    # Datos por día
    row = 6
    for dia in data['por_dia']:
        ws[f'A{row}'] = dia['fecha_entrega']
        ws[f'B{row}'] = dia['cantidad_pedidos']
        ws[f'C{row}'] = dia['total_dia'] or 0
        ws[f'C{row}'].number_format = money_format
        
        for col in ['A', 'B', 'C']:
            ws[f'{col}{row}'].border = border
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
        ws[f'C{row}'].alignment = Alignment(horizontal='right')
        row += 1
    
    # Total final
    row += 1
    ws[f'A{row}'] = "TOTAL MES"
    ws[f'A{row}'].font = total_font
    ws[f'B{row}'] = data['resumen']['total_pedidos']
    ws[f'B{row}'].font = total_font
    ws[f'B{row}'].alignment = Alignment(horizontal='center')
    ws[f'C{row}'] = data['resumen']['total_ventas']
    ws[f'C{row}'].font = total_font
    ws[f'C{row}'].number_format = money_format
    ws[f'C{row}'].fill = total_fill
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15
    
    filename = f"ventas_{anio}_{mes:02d}.xlsx"
    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    
    return FileResponse(filepath, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
