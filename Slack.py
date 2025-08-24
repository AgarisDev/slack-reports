import pandas as pd
import os
from pathlib import Path
import re

def find_column_by_patterns(df, patterns):
    """Busca una columna que coincida con alguno de los patrones dados"""
    df_columns = [col.lower().strip() for col in df.columns]
    
    for pattern in patterns:
        pattern_lower = pattern.lower()
        for i, col in enumerate(df_columns):
            if pattern_lower in col or col in pattern_lower:
                return df.columns[i]  # Retorna el nombre original de la columna
    return None

def convert_time_to_hours(time_str):
    """Convierte diferentes formatos de tiempo a horas decimales"""
    if pd.isna(time_str) or time_str == '' or time_str == 0:
        return 0
    
    # Si ya es un número, lo tratamos como horas
    try:
        return float(time_str)
    except:
        pass
    
    # Convertir a string para procesamiento
    time_str = str(time_str).strip().lower()
    
    # ✅ SOLUCION: Reemplazar coma por punto para formato europeo
    time_str = time_str.replace(',', '.')
    
    total_hours = 0
    
    # Primero intentar como número decimal puro (0.25, 1.5, etc.)
    try:
        total_hours = float(time_str)
        if total_hours > 0:
            return total_hours
    except:
        pass
    
    # Buscar patrones como "2h 30m", "1h", "45m", "2.5h"
    hour_pattern = r'(\d+(?:\.\d+)?)\s*[h|hrs|hour|hours]'
    minute_pattern = r'(\d+(?:\.\d+)?)\s*[m|min|mins|minute|minutes]'
    
    hours_match = re.findall(hour_pattern, time_str)
    minutes_match = re.findall(minute_pattern, time_str)
    
    if hours_match:
        total_hours += sum(float(h) for h in hours_match)
    
    if minutes_match:
        total_hours += sum(float(m) / 60 for m in minutes_match)
    
    return total_hours

def process_csv_files(folder_path, output_file="resumen_tickets.xlsx"):
    """Procesa todos los archivos CSV de una carpeta y genera un Excel con pestañas por usuario"""
    
    folder_path = Path(folder_path)
    csv_files = list(folder_path.glob("*.csv"))
    
    if not csv_files:
        print(f"No se encontraron archivos CSV en {folder_path}")
        return
    
    print(f"Encontrados {len(csv_files)} archivos CSV")
    
    # Patrones para buscar las columnas importantes
    assignee_patterns = ['assignee', 'assigned', 'usuario', 'user', 'responsable']
    time_patterns = ['time spent', 'timespent', 'spent time', 'tiempo', 'horas', 'hours']
    status_patterns = ['status', 'estado', 'state']
    task_patterns = ['task', 'taskid', 'task id', 'id', 'ticket', 'key']  # ✅ NUEVO: Patrones para TaskID
    
    all_data = []
    tickets_sin_tiempo = []  # ✅ NUEVA VARIABLE para tickets sin tiempo
    
    for csv_file in csv_files:
        print(f"Procesando: {csv_file.name}")
        
        try:
            # Leer el archivo CSV
            df = pd.read_csv(csv_file, encoding='utf-8')
            
            # Buscar las columnas importantes
            assignee_col = find_column_by_patterns(df, assignee_patterns)
            time_col = find_column_by_patterns(df, time_patterns)
            status_col = find_column_by_patterns(df, status_patterns)
            task_col = find_column_by_patterns(df, task_patterns)  # ✅ NUEVO: Buscar columna TaskID
            
            if not assignee_col:
                print(f"  ⚠️  No se encontró columna de usuario en {csv_file.name}")
                continue
                
            if not time_col:
                print(f"  ⚠️  No se encontró columna de tiempo en {csv_file.name}")
                continue
            
            print(f"  ✅ Usuario: {assignee_col}, Tiempo: {time_col}")
            if status_col:
                print(f"      Status: {status_col}")
            if task_col:  # ✅ NUEVO: Mostrar columna TaskID encontrada
                print(f"      TaskID: {task_col}")
            
            # Extraer nombre del canal del archivo (sin extensión)
            canal = csv_file.stem
            
            # Procesar cada fila
            registros_archivo = 0
            registros_con_tiempo = 0
            tickets_sin_tiempo_archivo = 0  # ✅ CONTADOR para tickets sin tiempo
            
            for _, row in df.iterrows():
                usuario = row[assignee_col]
                tiempo_raw = row[time_col]
                status = row[status_col] if status_col else "N/A"
                task_id = row[task_col] if task_col else "N/A"  # ✅ NUEVO: Extraer TaskID
                
                registros_archivo += 1
                
                # Debug: mostrar algunos ejemplos
                if registros_archivo <= 3:
                    print(f"    Ejemplo {registros_archivo}: Usuario='{usuario}', Tiempo='{tiempo_raw}'")
                
                # Saltar filas vacías
                if pd.isna(usuario) or usuario == '':
                    continue
                
                # Convertir tiempo a horas
                horas = convert_time_to_hours(tiempo_raw)
                
                # ✅ NUEVA FUNCIONALIDAD: Capturar tickets sin tiempo pero con status específico
                status_str = str(status).lower().strip()
                if (horas == 0 and 
                    ('in progress' in status_str or 'done' in status_str or 'inprogress' in status_str)):
                    tickets_sin_tiempo_archivo += 1
                    tickets_sin_tiempo.append({
                        'Usuario': str(usuario).strip(),
                        'Canal': canal,
                        'Status': status,
                        'TaskID': str(task_id) if task_id != "N/A" else "Sin ID",  # ✅ NUEVO: Incluir TaskID
                        'Tiempo_Original': tiempo_raw
                    })
                
                if horas > 0:  # Solo agregar si hay tiempo registrado
                    registros_con_tiempo += 1
                    all_data.append({
                        'Usuario': str(usuario).strip(),
                        'Canal': canal,
                        'Horas': horas,
                        'Status': status,
                        'Tiempo_Original': tiempo_raw
                    })
            
            print(f"    📊 Registros totales: {registros_archivo}, Con tiempo > 0: {registros_con_tiempo}, Sin tiempo (In Progress/Done): {tickets_sin_tiempo_archivo}")
        
        except Exception as e:
            print(f"  ❌ Error procesando {csv_file.name}: {str(e)}")
    
    if not all_data:
        print("No se pudo procesar ningún dato.")
        return
    
    # Convertir a DataFrame
    df_total = pd.DataFrame(all_data)
    
    # Resumen por usuario y canal
    resumen = df_total.groupby(['Usuario', 'Canal'])['Horas'].sum().reset_index()
    
    print(f"\n📊 Resumen procesado:")
    print(f"   • Total de registros: {len(df_total)}")
    print(f"   • Usuarios únicos: {df_total['Usuario'].nunique()}")
    print(f"   • Canales únicos: {df_total['Canal'].nunique()}")
    print(f"   • Horas totales: {df_total['Horas'].sum():.2f}")
    print(f"   • Tickets sin tiempo (In Progress/Done): {len(tickets_sin_tiempo)}")  # ✅ NUEVA LÍNEA
    
    # Crear Excel con pestañas por usuario
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Pestaña de resumen general
        resumen_pivot = resumen.pivot(index='Usuario', columns='Canal', values='Horas').fillna(0)
        resumen_pivot['Total'] = resumen_pivot.sum(axis=1)
        resumen_pivot.to_excel(writer, sheet_name='Resumen General')
        
        # ✅ NUEVA PESTAÑA: Tickets sin tiempo registrado
        if tickets_sin_tiempo:
            df_sin_tiempo = pd.DataFrame(tickets_sin_tiempo)
            
            # Resumen agrupado por usuario y canal (cantidad de tickets)
            resumen_sin_tiempo = df_sin_tiempo.groupby(['Usuario', 'Canal']).size().reset_index(name='Cantidad_Tickets')
            resumen_sin_tiempo_pivot = resumen_sin_tiempo.pivot(index='Usuario', columns='Canal', values='Cantidad_Tickets').fillna(0)
            resumen_sin_tiempo_pivot['Total_Tickets'] = resumen_sin_tiempo_pivot.sum(axis=1)
            resumen_sin_tiempo_pivot.to_excel(writer, sheet_name='Tickets Sin Tiempo')
            
            # ✅ NUEVO: Lista detallada con TaskIDs específicos
            detalle_sin_tiempo = df_sin_tiempo[['Usuario', 'Canal', 'Status', 'TaskID']].copy()
            detalle_sin_tiempo.to_excel(writer, sheet_name='Detalle Sin Tiempo', index=False)
        
        # Pestaña por cada usuario
        for usuario in sorted(df_total['Usuario'].unique()):
            datos_usuario = df_total[df_total['Usuario'] == usuario]
            
            # Resumen por canal para este usuario
            resumen_usuario = datos_usuario.groupby('Canal').agg({
                'Horas': 'sum',
                'Status': lambda x: ', '.join(x.unique())
            }).reset_index()
            
            # Limpiar nombre para la pestaña (Excel tiene límites)
            nombre_pestaña = str(usuario)[:31]  # Excel límite de 31 caracteres
            
            resumen_usuario.to_excel(writer, sheet_name=nombre_pestaña, index=False)
    
    print(f"\n✅ Archivo Excel generado: {output_file}")
    pestanas_totales = df_total['Usuario'].nunique() + 1
    if tickets_sin_tiempo:
        pestanas_totales += 2  # ✅ ACTUALIZADO: Ahora son 2 pestañas adicionales
        print(f"   • Pestañas creadas: {pestanas_totales} (incluye 'Tickets Sin Tiempo' y 'Detalle Sin Tiempo')")
    else:
        print(f"   • Pestañas creadas: {pestanas_totales}")

# Función principal
def main():
    # Configurar aquí la ruta de tu carpeta con los archivos CSV
    CARPETA_CSV = r"C:\Users\lenovo\Downloads\Trackers Slack"  # ⬅️ CAMBIAR ESTA RUTA
    ARCHIVO_SALIDA = "resumen_tickets_slack.xlsx"
    
    print("🚀 Iniciando procesamiento de tickets de Slack...")
    print(f"📁 Carpeta: {CARPETA_CSV}")
    print(f"📄 Salida: {ARCHIVO_SALIDA}")
    print("-" * 50)
    
    process_csv_files(CARPETA_CSV, ARCHIVO_SALIDA)

if __name__ == "__main__":
    main()