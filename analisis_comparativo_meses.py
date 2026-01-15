import openpyxl
from collections import defaultdict
import csv
from datetime import datetime

# Mapeo de archivos a meses
archivos_mensuales = {
    'Marzo': 'InformeVentas_Marzo14.01.2026_20_00_59.xlsx',
    'Julio': 'InformeVentas_Julio14.01.2026_20_00_02.xlsx',
    'Agosto': 'InformeVentas_Agosto14.01.2026_19_59_21.xlsx',
    'Septiembre': 'InformeVentas_septiembre14.01.2026_19_52_44.xlsx',
    'Noviembre': 'InformeVentas_Noviembre14.01.2026_19_51_48.xlsx'
}

print("="*120)
print(" "*40 + "ANÁLISIS COMPARATIVO DE VENTAS ZANO")
print(" "*35 + "ANÁLISIS MULTIMENSUAL - AÑO 2025")
print("="*120)

# Función para extraer datos de cada archivo Excel
def extraer_datos_ventas(archivo, mes):
    try:
        wb = openpyxl.load_workbook(archivo)
        ws = wb.active
        
        datos = []
        filas = list(ws.iter_rows(values_only=True))
        
        # La primera fila son headers
        headers = filas[0] if filas else []
        
        # Buscar índices de columnas
        indices = {}
        for i, h in enumerate(headers):
            h_str = str(h).strip().lower() if h else ''
            if 'fecha' in h_str:
                indices['fecha'] = i
            elif 'total' in h_str:
                indices['total'] = i
            elif 'canal' in h_str and 'venta' in h_str:
                indices['canal'] = i
            elif 'local' in h_str or 'tienda' in h_str:
                indices['local'] = i
            elif 'estado' in h_str:
                indices['estado'] = i
            elif 'tipo doc' in h_str or 'tipo' in h_str:
                indices['tipo_doc'] = i
            elif 'mesa' in h_str:
                indices['mesa'] = i
            elif 'mesero' in h_str:
                indices['mesero'] = i
            elif 'canal' in h_str and 'delivery' in h_str:
                indices['delivery'] = i
        
        # Extraer ventas
        for fila in filas[1:]:
            if not fila or not any(fila):
                continue
            
            try:
                # Verificar que sea una venta activa
                estado = str(fila[indices.get('estado', -1)]) if 'estado' in indices else 'Activa'
                if estado and 'anulad' in estado.lower():
                    continue
                
                total = fila[indices.get('total', 20)] if 'total' in indices else 0
                try:
                    total = float(total) if total else 0
                except:
                    total = 0
                
                if total > 0:
                    fecha = fila[indices.get('fecha', 0)] if 'fecha' in indices else ''
                    canal = str(fila[indices.get('canal', 27)]) if 'canal' in indices else 'Salon'
                    local = str(fila[indices.get('local', 4)]) if 'local' in indices else 'Miraflores'
                    delivery = str(fila[indices.get('delivery', 28)]) if 'delivery' in indices else '-'
                    
                    datos.append({
                        'Mes': mes,
                        'Fecha': str(fecha),
                        'Local': local,
                        'Canal': canal,
                        'Delivery': delivery,
                        'Total': total
                    })
            except Exception as e:
                continue
        
        return datos
    except Exception as e:
        print(f"Error al leer {archivo}: {e}")
        return []

# Cargar datos de todos los meses
print("\n📂 CARGANDO DATOS DE TODOS LOS MESES...")
print("-"*120)

datos_por_mes = {}
resumen_mensual = {}

for mes, archivo in archivos_mensuales.items():
    print(f"Procesando {mes}...", end=" ")
    datos = extraer_datos_ventas(archivo, mes)
    datos_por_mes[mes] = datos
    
    # Calcular resumen
    total_ventas = sum(d['Total'] for d in datos)
    total_tickets = len(datos)
    ticket_promedio = total_ventas / total_tickets if total_tickets > 0 else 0
    
    # Contar por canal
    canales = defaultdict(int)
    for d in datos:
        canales[d['Canal']] += 1
    
    resumen_mensual[mes] = {
        'ventas': total_ventas,
        'tickets': total_tickets,
        'ticket_promedio': ticket_promedio,
        'canales': dict(canales)
    }
    
    print(f"✓ {total_tickets} tickets | S/ {total_ventas:,.2f} | Ticket Prom: S/ {ticket_promedio:.2f}")

# 1. RESUMEN COMPARATIVO MENSUAL
print("\n\n📊 RESUMEN COMPARATIVO MENSUAL")
print("="*120)
print(f"{'Mes':<15} {'Total Tickets':>15} {'Ventas S/':>18} {'Ticket Promedio':>18} {'Crecimiento %':>15}")
print("-"*120)

orden_meses = ['Marzo', 'Julio', 'Agosto', 'Septiembre', 'Noviembre']
ventas_previas = None

for mes in orden_meses:
    if mes in resumen_mensual:
        datos = resumen_mensual[mes]
        
        # Calcular crecimiento
        if ventas_previas is not None and ventas_previas > 0:
            crecimiento = ((datos['ventas'] - ventas_previas) / ventas_previas * 100)
            crec_str = f"{crecimiento:+.1f}%"
        else:
            crec_str = "Base"
        
        print(f"{mes:<15} {datos['tickets']:>15,} {datos['ventas']:>18,.2f} "
              f"S/ {datos['ticket_promedio']:>15,.2f} {crec_str:>15}")
        
        ventas_previas = datos['ventas']

# Totales
total_tickets_all = sum(r['tickets'] for r in resumen_mensual.values())
total_ventas_all = sum(r['ventas'] for r in resumen_mensual.values())
ticket_prom_global = total_ventas_all / total_tickets_all if total_tickets_all > 0 else 0

print("-"*120)
print(f"{'TOTAL':<15} {total_tickets_all:>15,} {total_ventas_all:>18,.2f} S/ {ticket_prom_global:>15,.2f}")

# 2. ANÁLISIS POR CANAL DE VENTA
print("\n\n🛒 ANÁLISIS POR CANAL DE VENTA (CONSOLIDADO)")
print("="*120)

canales_consolidado = defaultdict(lambda: {'tickets': 0, 'ventas': 0})
for mes, datos in datos_por_mes.items():
    for d in datos:
        canal = d['Canal']
        canales_consolidado[canal]['tickets'] += 1
        canales_consolidado[canal]['ventas'] += d['Total']

print(f"{'Canal':<20} {'Tickets':>15} {'Ventas S/':>18} {'% Tickets':>12} {'Ticket Prom':>15}")
print("-"*120)

canales_ordenados = sorted(canales_consolidado.items(), key=lambda x: x[1]['ventas'], reverse=True)
for canal, datos in canales_ordenados:
    porcentaje = (datos['tickets'] / total_tickets_all * 100) if total_tickets_all > 0 else 0
    ticket_prom = datos['ventas'] / datos['tickets'] if datos['tickets'] > 0 else 0
    print(f"{canal:<20} {datos['tickets']:>15,} {datos['ventas']:>18,.2f} {porcentaje:>11,.1f}% S/ {ticket_prom:>12,.2f}")

# 3. ANÁLISIS POR TIENDA/LOCAL
print("\n\n🏪 ANÁLISIS POR TIENDA/LOCAL (CONSOLIDADO)")
print("="*120)

locales_consolidado = defaultdict(lambda: {'tickets': 0, 'ventas': 0})
for mes, datos in datos_por_mes.items():
    for d in datos:
        local = d['Local']
        locales_consolidado[local]['tickets'] += 1
        locales_consolidado[local]['ventas'] += d['Total']

print(f"{'Local':<20} {'Tickets':>15} {'Ventas S/':>18} {'% Ventas':>12} {'Ticket Prom':>15}")
print("-"*120)

locales_ordenados = sorted(locales_consolidado.items(), key=lambda x: x[1]['ventas'], reverse=True)
for local, datos in locales_ordenados:
    porcentaje = (datos['ventas'] / total_ventas_all * 100) if total_ventas_all > 0 else 0
    ticket_prom = datos['ventas'] / datos['tickets'] if datos['tickets'] > 0 else 0
    print(f"{local:<20} {datos['tickets']:>15,} {datos['ventas']:>18,.2f} {porcentaje:>11,.1f}% S/ {ticket_prom:>12,.2f}")

# 4. CANALES POR MES
print("\n\n📅 DISTRIBUCIÓN DE CANALES POR MES")
print("="*120)

for mes in orden_meses:
    if mes in resumen_mensual:
        print(f"\n{mes.upper()}:")
        canales_mes = resumen_mensual[mes]['canales']
        total_mes = sum(canales_mes.values())
        
        canales_ordenados_mes = sorted(canales_mes.items(), key=lambda x: x[1], reverse=True)
        for canal, tickets in canales_ordenados_mes:
            porcentaje = (tickets / total_mes * 100) if total_mes > 0 else 0
            print(f"  {canal:<20} {tickets:>6,} tickets ({porcentaje:>5.1f}%)")

# 5. ANÁLISIS DE DELIVERY
print("\n\n🚴 ANÁLISIS DE PLATAFORMAS DE DELIVERY")
print("="*120)

delivery_consolidado = defaultdict(lambda: {'tickets': 0, 'ventas': 0})
for mes, datos in datos_por_mes.items():
    for d in datos:
        if 'delivery' in d['Canal'].lower():
            plataforma = d['Delivery'] if d['Delivery'] and d['Delivery'] != '-' else 'Directo'
            delivery_consolidado[plataforma]['tickets'] += 1
            delivery_consolidado[plataforma]['ventas'] += d['Total']

if delivery_consolidado:
    print(f"{'Plataforma':<20} {'Tickets':>15} {'Ventas S/':>18} {'Ticket Prom':>15}")
    print("-"*120)
    
    delivery_ordenados = sorted(delivery_consolidado.items(), key=lambda x: x[1]['ventas'], reverse=True)
    for plataforma, datos in delivery_ordenados:
        ticket_prom = datos['ventas'] / datos['tickets'] if datos['tickets'] > 0 else 0
        print(f"{plataforma:<20} {datos['tickets']:>15,} {datos['ventas']:>18,.2f} S/ {ticket_prom:>12,.2f}")

# 6. INSIGHTS CLAVE
print("\n\n💡 INSIGHTS CLAVE DEL ANÁLISIS MULTIMENSUAL")
print("="*120)

# Mejor mes
mejor_mes_ventas = max(resumen_mensual.items(), key=lambda x: x[1]['ventas'])
mejor_mes_tickets = max(resumen_mensual.items(), key=lambda x: x[1]['tickets'])

# Crecimiento
ventas_ordenadas = [resumen_mensual[mes]['ventas'] for mes in orden_meses if mes in resumen_mensual]
if len(ventas_ordenadas) > 1:
    crecimiento_total = ((ventas_ordenadas[-1] - ventas_ordenadas[0]) / ventas_ordenadas[0] * 100)
else:
    crecimiento_total = 0

# Canal principal
canal_principal = max(canales_consolidado.items(), key=lambda x: x[1]['ventas'])

print(f"1.  Total periodo analizado: {len(resumen_mensual)} meses")
print(f"2.  Ventas totales del periodo: S/ {total_ventas_all:,.2f}")
print(f"3.  Total de tickets emitidos: {total_tickets_all:,}")
print(f"4.  Ticket promedio del periodo: S/ {ticket_prom_global:.2f}")
print(f"5.  Mejor mes por ventas: {mejor_mes_ventas[0]} con S/ {mejor_mes_ventas[1]['ventas']:,.2f}")
print(f"6.  Mejor mes por tickets: {mejor_mes_tickets[0]} con {mejor_mes_tickets[1]['tickets']:,} tickets")
print(f"7.  Crecimiento del periodo: {crecimiento_total:+.1f}% ({orden_meses[0]} vs {orden_meses[-1]})")
print(f"8.  Canal principal: {canal_principal[0]} con S/ {canal_principal[1]['ventas']:,.2f}")
print(f"9.  Participación del canal principal: {(canal_principal[1]['ventas']/total_ventas_all*100):.1f}%")

if locales_ordenados:
    local_principal = locales_ordenados[0]
    print(f"10. Tienda líder: {local_principal[0]} con S/ {local_principal[1]['ventas']:,.2f}")

print("\n" + "="*120)
print("✅ Análisis comparativo multimensual completado")
print("="*120)

# Exportar datos
print("\n📁 Exportando datos consolidados...")
with open('analisis_ventas_mensuales.csv', 'w', newline='', encoding='utf-8-sig') as f:
    writer = csv.DictWriter(f, fieldnames=['Mes', 'Fecha', 'Local', 'Canal', 'Delivery', 'Total'])
    writer.writeheader()
    for mes, datos in datos_por_mes.items():
        writer.writerows(datos)

print(f"✓ Datos exportados a: analisis_ventas_mensuales.csv")

# Exportar resumen
with open('resumen_mensual_ventas.csv', 'w', newline='', encoding='utf-8-sig') as f:
    writer = csv.writer(f)
    writer.writerow(['Mes', 'Total_Tickets', 'Ventas_S/', 'Ticket_Promedio'])
    for mes in orden_meses:
        if mes in resumen_mensual:
            datos = resumen_mensual[mes]
            writer.writerow([mes, datos['tickets'], datos['ventas'], datos['ticket_promedio']])

print(f"✓ Resumen mensual exportado a: resumen_mensual_ventas.csv")
print(f"\n📊 Total de tickets procesados: {total_tickets_all:,}")
