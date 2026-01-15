from bs4 import BeautifulSoup
from collections import defaultdict
import csv

# Leer el archivo HTML
with open('ConsolidadoDeVentasPorProductos.xls', 'r', encoding='utf-8') as file:
    html_content = file.read()

soup = BeautifulSoup(html_content, 'html.parser')

# Función para extraer datos de una tienda
def extraer_datos_tienda(tabla, nombre_tienda):
    datos = []
    filas = tabla.find_all('tr')
    
    for fila in filas:
        columnas = fila.find_all('td')
        if len(columnas) >= 8:
            try:
                producto = columnas[0].text.strip()
                if producto and not any(x in producto.lower() for x in ['cantidad', 'total', 'tostadas francesas']):
                    # Verificar que tenga datos numéricos
                    cantidad = int(columnas[2].text.strip())
                    datos.append({
                        'Tienda': nombre_tienda,
                        'Producto': producto,
                        'Categoria': columnas[1].text.strip(),
                        'Cantidad_Vendida': cantidad,
                        'Salones': int(columnas[3].text.strip()),
                        'Venta_Rapida': int(columnas[4].text.strip()),
                        'Delivery': int(columnas[5].text.strip()),
                        'Reserva': int(columnas[6].text.strip()),
                        'Importe': float(columnas[7].text.strip())
                    })
            except (ValueError, IndexError):
                continue
    
    return datos

# Buscar las tablas de productos
tablas = soup.find_all('table')
datos_totales = []

# *** SOLO EXTRAER DATOS DE MIRAFLORES ***
for i, tabla in enumerate(tablas):
    texto = tabla.get_text()
    if 'Miraflores' in texto and 'Cantidad productos vendidos' in texto:
        if i + 1 < len(tablas):
            datos_totales.extend(extraer_datos_tienda(tablas[i + 1], 'Miraflores'))
        break

print("="*100)
print(" "*30 + "ANÁLISIS DE VENTAS ZANO")
print(" "*33 + "TIENDA: MIRAFLORES")
print(" "*25 + "Periodo: 01-12-2025 al 31-12-2025")
print("="*100)

# 1. RESUMEN EJECUTIVO
print("\n📊 RESUMEN EJECUTIVO - MIRAFLORES")
print("-"*100)

total_unidades = sum(d['Cantidad_Vendida'] for d in datos_totales)
total_ventas = sum(d['Importe'] for d in datos_totales)
total_skus = len(set(d['Producto'] for d in datos_totales))
ticket_promedio = total_ventas / total_unidades if total_unidades > 0 else 0

print(f"{'Métrica':<30} {'Valor':>20}")
print("-"*100)
print(f"{'Total Unidades Vendidas':<30} {total_unidades:>20,}")
print(f"{'Facturación Total':<30} {'S/ ' + f'{total_ventas:,.2f}':>20}")
print(f"{'SKUs Activos':<30} {total_skus:>20,}")
print(f"{'Ticket Promedio':<30} {'S/ ' + f'{ticket_promedio:,.2f}':>20}")

# 2. TOP 10 CATEGORÍAS POR VENTAS
print("\n\n📈 TOP 10 CATEGORÍAS POR FACTURACIÓN")
print("-"*100)

categorias = defaultdict(lambda: {'unidades': 0, 'ventas': 0})
for dato in datos_totales:
    categorias[dato['Categoria']]['unidades'] += dato['Cantidad_Vendida']
    categorias[dato['Categoria']]['ventas'] += dato['Importe']

top_categorias = sorted(categorias.items(), key=lambda x: x[1]['ventas'], reverse=True)[:10]
print(f"{'Categoria':<30} {'Unidades':>12} {'Ventas S/':>15} {'% Ventas':>10}")
print("-"*100)
for cat, datos in top_categorias:
    porcentaje = (datos['ventas'] / total_ventas * 100) if total_ventas > 0 else 0
    print(f"{cat:<30} {datos['unidades']:>12,} {datos['ventas']:>15,.2f} {porcentaje:>9,.1f}%")

# 3. TOP 20 PRODUCTOS MÁS VENDIDOS
print("\n\n🏆 TOP 20 PRODUCTOS MÁS VENDIDOS (POR UNIDADES)")
print("-"*100)

productos = defaultdict(lambda: {'unidades': 0, 'ventas': 0})
for dato in datos_totales:
    productos[dato['Producto']]['unidades'] += dato['Cantidad_Vendida']
    productos[dato['Producto']]['ventas'] += dato['Importe']

top_productos_unidades = sorted(productos.items(), key=lambda x: x[1]['unidades'], reverse=True)[:20]
print(f"{'Producto':<50} {'Unidades':>10} {'Ventas S/':>12} {'Precio Prom':>12}")
print("-"*100)
for prod, datos in top_productos_unidades:
    precio_prom = datos['ventas'] / datos['unidades'] if datos['unidades'] > 0 else 0
    prod_corto = prod[:50]
    print(f"{prod_corto:<50} {datos['unidades']:>10,} {datos['ventas']:>12,.2f} {precio_prom:>12,.2f}")

# 4. TOP 20 PRODUCTOS POR FACTURACIÓN
print("\n\n💰 TOP 20 PRODUCTOS POR FACTURACIÓN")
print("-"*100)

top_productos_ventas = sorted(productos.items(), key=lambda x: x[1]['ventas'], reverse=True)[:20]
for i, (prod, datos) in enumerate(top_productos_ventas, 1):
    prod_corto = prod[:60]
    print(f"{i:2d}. {prod_corto:<60} | {datos['unidades']:>4,.0f} un. | S/ {datos['ventas']:>10,.2f}")

# 5. ANÁLISIS POR CANAL DE VENTA
print("\n\n🛒 DISTRIBUCIÓN POR CANAL DE VENTA")
print("-"*100)

canales = {
    'Salones': sum(d['Salones'] for d in datos_totales),
    'Venta_Rapida': sum(d['Venta_Rapida'] for d in datos_totales),
    'Delivery': sum(d['Delivery'] for d in datos_totales),
    'Reserva': sum(d['Reserva'] for d in datos_totales)
}

canales_ordenados = sorted(canales.items(), key=lambda x: x[1], reverse=True)
print(f"{'Canal':<20} {'Unidades':>12} {'Porcentaje':>12}")
print("-"*100)
for canal, unidades in canales_ordenados:
    porcentaje = (unidades / total_unidades * 100) if total_unidades > 0 else 0
    print(f"{canal:<20} {unidades:>12,} {porcentaje:>11,.2f}%")

# 6. TICKET PROMEDIO POR CATEGORÍA
print("\n\n💵 TICKET PROMEDIO POR CATEGORÍA (Top 15)")
print("-"*100)

cat_con_precio = [(cat, datos['ventas'] / datos['unidades'], datos['unidades']) 
                  for cat, datos in categorias.items() if datos['unidades'] > 0]
cat_con_precio.sort(key=lambda x: x[1], reverse=True)

print(f"{'Categoria':<30} {'Precio Prom':>12} {'Unidades':>12}")
print("-"*100)
for cat, precio, unidades in cat_con_precio[:15]:
    print(f"{cat:<30} S/ {precio:>10,.2f} {unidades:>12,}")

# 7. ANÁLISIS DE PRODUCTOS RAPPI
print("\n\n🚴 ANÁLISIS DE PRODUCTOS RAPPI/DELIVERY")
print("-"*100)

productos_rp = [d for d in datos_totales if any(x in d['Producto'] for x in ['RP', 'Rp', 'RPD'])]
skus_rp = len(set(d['Producto'] for d in productos_rp))
unidades_rp = sum(d['Cantidad_Vendida'] for d in productos_rp)
ventas_rp = sum(d['Importe'] for d in productos_rp)

print(f"Total SKUs con Rappi: {skus_rp}")
print(f"Unidades vendidas: {unidades_rp:,}")
print(f"Facturación: S/ {ventas_rp:,.2f}")
print(f"Participación en ventas: {(ventas_rp / total_ventas * 100):.2f}%")

# 8. INSIGHTS CLAVE
print("\n\n💡 INSIGHTS CLAVE DEL NEGOCIO - MIRAFLORES")
print("-"*100)

canal_principal = canales_ordenados[0]
categoria_top = top_categorias[0]
producto_top_unidades = top_productos_unidades[0]
producto_top_ventas = top_productos_ventas[0]

print(f"1. Total unidades vendidas: {total_unidades:,}")
print(f"2. Facturación total: S/ {total_ventas:,.2f}")
print(f"3. Ticket promedio: S/ {ticket_promedio:.2f}")
print(f"4. Canal predominante: {canal_principal[0]} con {(canal_principal[1]/total_unidades*100):.1f}% de las ventas")
print(f"5. Categoría más rentable: {categoria_top[0]} (S/ {categoria_top[1]['ventas']:,.2f})")
print(f"6. Producto más vendido: {producto_top_unidades[0]} ({producto_top_unidades[1]['unidades']:.0f} un.)")
print(f"7. Producto de mayor facturación: {producto_top_ventas[0]} (S/ {producto_top_ventas[1]['ventas']:,.2f})")
print(f"8. Participación de Venta Rápida: {(canales['Venta_Rapida']/total_unidades*100):.1f}%")
print(f"9. Participación de Rappi/Delivery: {(ventas_rp / total_ventas * 100):.2f}%")
print(f"10. Total de SKUs activos: {len(productos)}")

print("\n" + "="*100)
print("✅ Análisis completado exitosamente - TIENDA MIRAFLORES")
print("="*100)

# Guardar resultados en CSV
with open('ventas_miraflores.csv', 'w', newline='', encoding='utf-8-sig') as f:
    writer = csv.DictWriter(f, fieldnames=['Tienda', 'Producto', 'Categoria', 'Cantidad_Vendida', 
                                           'Salones', 'Venta_Rapida', 'Delivery', 'Reserva', 'Importe'])
    writer.writeheader()
    writer.writerows(datos_totales)

print(f"\n📁 Datos exportados a: ventas_miraflores.csv")
print(f"📊 Total de registros exportados: {len(datos_totales)}")
