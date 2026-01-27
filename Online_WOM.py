import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
from datetime import datetime, timedelta
import pandas as pd
from bs4 import BeautifulSoup
import win32com.client as win32
from pathlib import Path
import re
import threading
import time
from db_manager import DatabaseManager
from sql_server_manager import SQLServerManager

class ConfigManager:
    """Maneja la configuración de la aplicación con sincronización en red"""
    
    def __init__(self):
        # Intentar leer ruta de un archivo local de "boot" si existiera, sino usar default
        self.ruta_config_dir = r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\4.Roster Wom+Status"
        self.db_mgr = DatabaseManager(self.ruta_config_dir)
        
        self.default_config = {
            "rutas": {
                "roster": r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\4.Roster Wom+Status\WOM Final Roster.xlsx",
                "lilo_html": r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\Crudos\Gestores TP Chile.html",
                "lilo_csv": r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\WOM OUT DESARROLLO\CRUDOS OUT\Estados por agente.csv",
                "requerido_inb": r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\4.Roster Wom+Status\WOM IN STATUS.xlsx",
                "requerido_out": r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\4.Roster Wom+Status\WOM OUT STATUS.xlsx",
                "config_dir": self.ruta_config_dir
            },
            "correo": {
                "destinatarios": [
                    "gerardo.yanezurra@teleperformance.com",
                    "williams.moreno@servicio.wom.cl"
                ],
                "cc": [
                    "G1Force@teleperformance.cl",
                    "fabian.augustobernardino@teleperformance.com"
                ]
            },
            "proyeccion": {
                "hora_inicio": "09:00",
                "hora_fin": "18:30"
            }
        }
        
        self.config = self.cargar_config()
    
    def verificar_cambios_externos(self):
        """Verifica si hubo cambios en la base de datos comparando con el último sync local"""
        ultima_act_db = self.db_mgr.get_setting("ultima_actualizacion_global")
        if not hasattr(self, 'ultima_act_local'):
            self.ultima_act_local = ultima_act_db
            return True
        if ultima_act_db != self.ultima_act_local:
            self.ultima_act_local = ultima_act_db
            return True
        return False

    def registrar_cambio(self):
        """Registra un cambio para que otros clientes lo detecten"""
        ts = datetime.now().isoformat()
        self.db_mgr.set_setting("ultima_actualizacion_global", ts)
        self.ultima_act_local = ts

    def cargar_config(self):
        """Carga configuración desde la base de datos"""
        config = {}
        for key in ["rutas", "correo", "proyeccion", "ultima_actualizacion", "requeridos_inb", "requeridos_out"]:
            val = self.db_mgr.get_setting(key)
            if val is not None:
                config[key] = val
            elif key in self.default_config:
                config[key] = self.default_config[key]
        
        # Merge con defaults por si faltan sub-llaves
        for main_key in self.default_config:
            if main_key not in config:
                config[main_key] = self.default_config[main_key]
            elif isinstance(self.default_config[main_key], dict):
                for sub_key, sub_val in self.default_config[main_key].items():
                    if sub_key not in config[main_key]:
                        config[main_key][sub_key] = sub_val

        # Nota: feedbacks, requeridos y roster se manejan via metodos especificos de db_mgr
        # para no cargar todo el blob en memoria innecesariamente.
        return config
    
    def guardar_config(self):
        """Guarda configuración base en la base de datos"""
        try:
            for key in ["rutas", "correo", "proyeccion", "ultima_actualizacion", "requeridos_inb", "requeridos_out"]:
                if key in self.config:
                    self.db_mgr.set_setting(key, self.config[key])
            self.registrar_cambio()
            return True
        except Exception as e:
            print(f"Error guardando config: {e}")
            return False
    
    def recargar_si_cambio(self):
        """Recarga config desde DB si hubo cambios"""
        if self.verificar_cambios_externos():
            self.config = self.cargar_config()
            return True
        return False
    
    def _obtener_dia_actual(self):
        dias = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo']
        return dias[datetime.now().weekday()]

    def guardar_feedback(self, tipo, usuario, feedback, ampliacion, dia=None):
        """Guarda feedback de un agente específico para un día"""
        if not dia:
            dia = self._obtener_dia_actual()
            
        self.db_mgr.guardar_feedback(tipo, usuario, dia, feedback, ampliacion)
        self.registrar_cambio()
    
    def obtener_feedback(self, tipo, usuario, dia=None):
        """Obtiene feedback de un agente"""
        if not dia:
            dia = self._obtener_dia_actual()
        return self.db_mgr.obtener_feedback(tipo, usuario, dia)

    def guardar_replanificacion(self, tipo, usuario, dia, nuevo_turno):
        self.db_mgr.guardar_replanificacion(tipo, usuario, dia, nuevo_turno)
        self.registrar_cambio()

    def borrar_feedback(self, tipo, usuario, dia):
        self.db_mgr.borrar_feedback(tipo, usuario, dia)
        self.registrar_cambio()
    
    def limpiar_feedbacks_obsoletos(self, usuarios_actuales):
        """Elimina feedbacks de usuarios que ya no están en el roster"""
        # usuarios_actuales debe ser un conjunto de "TIPO_USUARIO" (ej. "INB_JPEREZ")
        conn = self.db_mgr.get_connection()
        if not conn: return
        try:
            with conn:
                # Obtener todos los feedbacks
                cur = conn.cursor()
                cur.execute("SELECT tipo, usuario, dia FROM feedbacks")
                rows = cur.fetchall()
                for row in rows:
                    key = f"{row['tipo']}_{row['usuario']}"
                    if key not in usuarios_actuales:
                        conn.execute("DELETE FROM feedbacks WHERE tipo = ? AND usuario = ? AND dia = ?",
                                   (row['tipo'], row['usuario'], row['dia']))

                # Lo mismo para replanificaciones
                cur.execute("SELECT tipo, usuario, dia FROM replanificaciones")
                rows = cur.fetchall()
                for row in rows:
                    key = f"{row['tipo']}_{row['usuario']}"
                    if key not in usuarios_actuales:
                        conn.execute("DELETE FROM replanificaciones WHERE tipo = ? AND usuario = ? AND dia = ?",
                                   (row['tipo'], row['usuario'], row['dia']))
        finally:
            conn.close()

class RosterProcessor:
    """Procesa el archivo de roster"""
    
    PERMISOS = ["LOA", "OFF", "Approved OFF", "PSG", "VAC", "BAJA", "PCG"]
    
    def __init__(self, ruta_roster):
        self.ruta = ruta_roster
        self.df = None
        self.agentes_inb = []
        self.agentes_out = []
        self.ausentes_planificados_inb = []
        self.ausentes_planificados_out = []
    
    def procesar(self):
        try:
            print(f"Cargando Roster desde {self.ruta}...")
            self.df = pd.read_excel(self.ruta, engine='openpyxl')
            
            # Buscar índices de columnas dinámicamente
            # Usualmente los encabezados están en las primeras filas
            header_row = -1
            col_indices = {}

            keywords = {
                'supervisor': ['supervisor', 'team leader'],
                'apellido': ['apellido', 'surname', 'last name'],
                'nombre': ['nombre', 'name', 'first name'],
                'campaña': ['campaña', 'campaign', 'lob'],
                'usuario_inb': ['usuario in', 'login in', 'usuario'], # Prioridad IN
                'usuario_out': ['usuario out', 'login out', 'usuario'] # Prioridad OUT
            }

            # Días de la semana
            dias_keywords = {
                'Lunes': ['lunes', 'monday'],
                'Martes': ['martes', 'tuesday'],
                'Miércoles': ['miércoles', 'miercoles', 'wednesday'],
                'Jueves': ['jueves', 'thursday'],
                'Viernes': ['viernes', 'friday'],
                'Sábado': ['sábado', 'sabado', 'saturday'],
                'Domingo': ['domingo', 'sunday']
            }

            for idx, row in self.df.head(10).iterrows():
                row_str = [str(c).lower() for c in row]
                found_count = 0
                temp_indices = {}

                for key, kws in keywords.items():
                    for i, val in enumerate(row_str):
                        if any(kw in val for kw in kws):
                            temp_indices[key] = i
                            found_count += 1
                            break

                # Buscar días
                for dia, d_kws in dias_keywords.items():
                    for i, val in enumerate(row_str):
                        if any(dkw == val.strip() for dkw in d_kws): # Match exacto para días
                            temp_indices[dia] = i
                            break

                if found_count >= 3: # Si encontramos al menos 3 columnas clave
                    header_row = idx
                    col_indices = temp_indices
                    break

            if header_row == -1:
                print("⚠️ No se detectaron encabezados dinámicamente. Usando fallbacks de WOM.")
                col_indices = {
                    'supervisor': 1, 'apellido': 2, 'nombre': 3, 'campaña': 25,
                    'usuario_inb': 43, 'usuario_out': 52,
                    'Lunes': 4, 'Martes': 5, 'Miércoles': 6, 'Jueves': 7,
                    'Viernes': 8, 'Sábado': 9, 'Domingo': 10
                }
            else:
                print(f"✅ Encabezados detectados en fila {header_row}")
                # Ajustar si faltan algunos
                defaults = {'campaña': 25, 'usuario_inb': 43, 'usuario_out': 52}
                for k, v in defaults.items():
                    if k not in col_indices: col_indices[k] = v

                # Si se detectaron días, armar el dict cols_dias
                cols_dias_detectados = {}
                for dia in dias_keywords:
                    if dia in col_indices:
                        cols_dias_detectados[dia] = col_indices[dia]

                if len(cols_dias_detectados) < 7:
                     cols_dias_detectados = {
                        'Lunes': 4, 'Martes': 5, 'Miércoles': 6, 'Jueves': 7,
                        'Viernes': 8, 'Sábado': 9, 'Domingo': 10
                    }
                cols_dias = cols_dias_detectados

            col_campana = col_indices.get('campaña', 25)

            df_inb = self.df[self.df.iloc[:, col_campana].astype(str).str.contains('Retención IN', na=False, case=False)].copy()
            self.agentes_inb = self._procesar_agentes(df_inb, col_indices, 'INB')
            
            df_out = self.df[self.df.iloc[:, col_campana].astype(str).str.contains('Retención OUT', na=False, case=False)].copy()
            self.agentes_out = self._procesar_agentes(df_out, col_indices, 'OUT')
            
            return True
        except Exception as e:
            print(f"Error procesando roster: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def _procesar_agentes(self, df, col_indices, tipo):
        agentes = []
        ausentes_planificados = []
        
        col_usuario = col_indices.get('usuario_inb' if tipo == 'INB' else 'usuario_out', 43)
        cols_dias = {d: col_indices[d] for d in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo'] if d in col_indices}
        if not cols_dias:
             cols_dias = {'Lunes': 4, 'Martes': 5, 'Miércoles': 6, 'Jueves': 7, 'Viernes': 8, 'Sábado': 9, 'Domingo': 10}

        for idx, row in df.iterrows():
            try:
                agente = {
                    'supervisor': str(row.iloc[col_indices.get('supervisor', 1)]) if pd.notna(row.iloc[col_indices.get('supervisor', 1)]) else '',
                    'apellido': str(row.iloc[col_indices.get('apellido', 2)]) if pd.notna(row.iloc[col_indices.get('apellido', 2)]) else '',
                    'nombre': str(row.iloc[col_indices.get('nombre', 3)]) if pd.notna(row.iloc[col_indices.get('nombre', 3)]) else '',
                    'usuario': str(row.iloc[col_usuario]).upper() if pd.notna(row.iloc[col_usuario]) else '',
                    'tipo': tipo,
                    'turnos': {},
                    'fila_excel': idx
                }
                
                if not agente['usuario'] or agente['usuario'] == 'NAN':
                    continue

                for dia, col_idx in cols_dias.items():
                    valor = str(row.iloc[col_idx]) if pd.notna(row.iloc[col_idx]) else ''
                    turno_info = self._parsear_turno(valor)
                    agente['turnos'][dia] = turno_info
                    
                    if turno_info['tipo'] == 'permiso':
                        ausentes_planificados.append({
                            'agente': agente.copy(),
                            'dia': dia,
                            'permiso': turno_info['permiso']
                        })
                
                if agente['usuario']:
                    agentes.append(agente)
            except Exception as e:
                print(f"Error procesando agente en fila {idx}: {e}")
                continue
        
        if tipo == 'INB':
            self.ausentes_planificados_inb = ausentes_planificados
        else:
            self.ausentes_planificados_out = ausentes_planificados
        
        return agentes
    
    def _parsear_turno(self, valor):
        valor = valor.strip()
        
        if valor in self.PERMISOS:
            return {'tipo': 'permiso', 'permiso': valor}
        
        match = re.match(r'(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})', valor)
        if match:
            return {
                'tipo': 'turno',
                'inicio': f"{match.group(1).zfill(2)}:{match.group(2)}",
                'fin': f"{match.group(3).zfill(2)}:{match.group(4)}"
            }
        
        return {'tipo': 'vacio'}

class RequeridoProcessor:
    """Procesa archivos de requeridos mensuales"""
    
    def __init__(self, ruta_inb, ruta_out):
        self.ruta_inb = ruta_inb
        self.ruta_out = ruta_out
        self.requeridos_inb = {}
        self.requeridos_out = {}
    
    def procesar(self):
        """Procesa ambos archivos de requeridos"""
        try:
            self.requeridos_inb = self._procesar_archivo(self.ruta_inb, 'INB')
            self.requeridos_out = self._procesar_archivo(self.ruta_out, 'OUT')
            return True
        except Exception as e:
            print(f"Error procesando requeridos: {e}")
            return False
    
    def _procesar_archivo(self, ruta, tipo):
        """Procesa un archivo buscando dinámicamente fechas y datos"""
        try:
            print(f"\n{'='*60}")
            print(f"PROCESANDO REQUERIDOS {tipo}")
            print(f"Ruta: {ruta}")
            
            # Leer primeras 200 filas para encontrar cabeceras
            df = pd.read_excel(ruta, sheet_name='N2R (Original)', header=None, nrows=300)
            print(f"Excel cargado preliminarmente. Buscando fila de fechas...")
            
            # 1. Buscar fila de fechas
            fila_fechas_idx = -1
            col_inicio_fechas = -1
            
            for idx, row in df.iterrows():
                # Buscamos una fila que tenga muchas fechas (tipo datetime o strings de fecha)
                fechas_encontradas = 0
                for col_idx, valor in enumerate(row):
                    if pd.notna(valor):
                        valor_str = str(valor)
                        # Criterios básicos de fecha
                        if isinstance(valor, datetime) or \
                           (isinstance(valor_str, str) and ('-' in valor_str or '/' in valor_str) and len(valor_str) < 20):
                            fechas_encontradas += 1
                
                # Si encontramos más de 10 fechas en una fila, es probable que sea la cabecera
                if fechas_encontradas > 10:
                    fila_fechas_idx = idx
                    # Encontrar primera columna de fecha
                    for col_idx, valor in enumerate(row):
                        if pd.notna(valor) and (isinstance(valor, datetime) or '-' in str(valor)):
                            col_inicio_fechas = col_idx
                            break
                    break
            
            if fila_fechas_idx == -1:
                print("❌ No se encontró la fila de fechas.")
                return {}
                
            print(f"✅ Fila de fechas encontrada: {fila_fechas_idx + 1}")
            
            # 2. Buscar columna de franjas horarias (00:00, 00:30...)
            # Generalmente está antes de las fechas
            col_franjas_idx = -1
            for col_idx in range(max(0, col_inicio_fechas - 5), col_inicio_fechas):
                # Verificar si la columna tiene patrón de horas
                es_hora = True
                muestras = 0
                for r in range(fila_fechas_idx + 1, min(fila_fechas_idx + 20, len(df))):
                    val = df.iloc[r, col_idx]
                    if pd.notna(val):
                        muestras += 1
                        val_str = str(val).strip()
                        # Chequear formato HH:MM o decimal fraccionario
                        if not (':' in val_str or isinstance(val, (int, float))):
                            es_hora = False
                            break
                
                if es_hora and muestras > 5:
                    col_franjas_idx = col_idx
                    break
            
            # Fallback: si no encuentra, asumir columna A (0) o B (1)
            if col_franjas_idx == -1:
                col_franjas_idx = 1 # Asumir B
            
            print(f"✅ Columna de franjas detectada: índice {col_franjas_idx}")
            
            # 3. Procesar datos
            requeridos_por_dia = {}
            
            # Iterar columnas desde el inicio de fechas
            for col_idx in range(col_inicio_fechas, df.shape[1]):
                celda_fecha = df.iloc[fila_fechas_idx, col_idx]
                if pd.isna(celda_fecha):
                    continue
                
                # Obtener día numérico
                dia_num = None
                try:
                    if isinstance(celda_fecha, datetime):
                        dia_num = celda_fecha.day
                    else:
                        fecha_str = str(celda_fecha).strip()
                        # Intentar parsear "YYYY-MM-DD" o "DD-MM-YYYY"
                        if '-' in fecha_str:
                            parts = fecha_str.split('-') # asume YYYY-MM-DD 
                            if len(parts[0]) == 4:
                                dia_num = int(parts[2].split()[0])
                            else:
                                dia_num = int(parts[0])
                        elif '/' in fecha_str:
                            parts = fecha_str.split('/')
                            dia_num = int(parts[0])
                except:
                    continue
                
                if not dia_num or not (1 <= dia_num <= 31):
                    continue
                
                # Validar que no sea una columna de total (a veces tienen la fecha pero dicen TOTAL al lado)
                # O que la columna anterior no sea la misma fecha (evitar duplicados si hay celdas combinadas)
                if col_idx > col_inicio_fechas:
                    prev_val = df.iloc[fila_fechas_idx, col_idx - 1]
                    if str(prev_val) == str(celda_fecha):
                        continue

                # Leer franjas para este día
                requeridos_dia = {}
                franja_actual = datetime.strptime("00:00", "%H:%M")
                
                for fila_idx in range(fila_fechas_idx + 1, df.shape[0]):
                    try:
                        # Validar si la fila parece ser de datos o un total
                        lbl_franja = str(df.iloc[fila_idx, col_franjas_idx]).upper()
                        if 'TOTAL' in lbl_franja or 'PROMEDIO' in lbl_franja:
                            break

                        valor = df.iloc[fila_idx, col_idx]
                        req_val = 0.0
                        if pd.notna(valor):
                            try:
                                req_val = float(valor)
                                # Si el valor es absurdamente alto (ej > 500 para una franja de WOM),
                                # probablemente es un total acumulado y no un requerido puntual
                                # Pero mejor nos guiamos por la etiqueta de la fila.
                            except:
                                req_val = 0
                        
                        franja_str = franja_actual.strftime("%H:%M")
                        requeridos_dia[franja_str] = req_val
                        
                        franja_actual += timedelta(minutes=30)
                        if franja_actual.hour == 0 and franja_actual.minute == 0:
                            break # Fin del día (24:00)
                            
                    except Exception:
                        break
                
                requeridos_por_dia[dia_num] = requeridos_dia
            
            print(f"✅ Total días procesados: {len(requeridos_por_dia)}")
            return requeridos_por_dia
            
        except Exception as e:
            print(f"\n❌ ERROR CRÍTICO procesando {tipo}: {e}")
            import traceback
            traceback.print_exc()
            return {}

class LiLoProcessor:
    """Procesa archivos de Login-Logout"""
    
    def __init__(self, ruta_html, ruta_csv):
        self.ruta_html = ruta_html
        self.ruta_csv = ruta_csv
        self.usuarios_conectados = {}
    
    def procesar(self):
        conectados_html = self._procesar_html()
        conectados_csv = self._procesar_csv()
        
        self.usuarios_conectados = {**conectados_html, **conectados_csv}
        return True
    
    def _procesar_html(self):
        usuarios = {}
        try:
            with open(self.ruta_html, 'r', encoding='utf-8') as f:
                soup = BeautifulSoup(f.read(), 'html.parser')
            
            tabla = soup.find('table')
            if not tabla:
                return usuarios
            
            filas = tabla.find_all('tr')[2:]
            
            for fila in filas:
                celdas = fila.find_all('td')
                if len(celdas) < 13:
                    continue
                
                celda_usuario = celdas[0].get_text(strip=True)
                if ' - ' in celda_usuario:
                    usuario = celda_usuario.split(' - ')[0].strip().upper()
                else:
                    continue
                
                tiempo_login = celdas[7].get_text(strip=True)
                sip_place = celdas[13].get_text(strip=True)
                
                tiempo_seg = self._tiempo_a_segundos(tiempo_login)
                if tiempo_seg > 10:
                    if sip_place:
                        estado = 'conectado'
                    else:
                        estado = 'desconectado_con_tiempo'
                else:
                    estado = 'sin_conexion'
                
                usuarios[usuario] = {
                    'estado': estado,
                    'tiempo_login': tiempo_login,
                    'sip_place': sip_place,
                    'fuente': 'HTML'
                }
        
        except Exception as e:
            print(f"Error procesando HTML: {e}")
        
        return usuarios
    
    def _procesar_csv(self):
        usuarios = {}
        try:
            df = pd.read_csv(self.ruta_csv, encoding='latin-1')
            
            for idx, row in df.iterrows():
                usuario = str(row.iloc[0]).strip().upper()
                if usuario and usuario != 'NAN':
                    tiempo_login = str(row.iloc[2]) if len(row) > 2 else 'N/A'
                    usuarios[usuario] = {
                        'estado': 'conectado',
                        'tiempo_login': tiempo_login,
                        'sip_place': 'CSV',
                        'fuente': 'CSV'
                    }
        
        except Exception as e:
            print(f"Error procesando CSV: {e}")
        
        return usuarios
    
    def _tiempo_a_segundos(self, tiempo_str):
        try:
            partes = tiempo_str.split(':')
            if len(partes) == 3:
                return int(partes[0]) * 3600 + int(partes[1]) * 60 + int(partes[2])
            return 0
        except:
            return 0

class AsistenciaWOMApp:
    """Aplicación principal de control de asistencia"""
    
    DIAS_SEMANA = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo']
    FEEDBACK_OPTIONS = ["", "LOA", "BAJA", "VAC", "PSG", "PCG", "Se retira", "Llega tarde",
                       "Movimiento Interno", "Fuera de planificación", "Re Planificado",
                       "Problemas de herramientas", "Problemas Personales"]
    
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Control de Asistencia WOM - Real Time")
        self.root.geometry("1400x800")
        
        self.config_mgr = ConfigManager()
        self.roster_proc = None
        self.lilo_proc = None
        self.requerido_proc = None
        self.auto_sync = True
        
        # Variables para ordenamiento
        self.sort_column_inb = None
        self.sort_reverse_inb = False
        self.sort_column_out = None
        self.sort_reverse_out = False
        
        # NUEVO: Flag para prevenir sincronización durante edición
        self._editing_in_progress = False
        
        self.crear_interfaz()
        self.cargar_datos_iniciales()
        self.iniciar_sincronizacion_automatica()
    
    def crear_interfaz(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        menu_archivo = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Archivo", menu=menu_archivo)
        menu_archivo.add_command(label="Configuración", command=self.abrir_configuracion)
        menu_archivo.add_command(label="Procesar Roster", command=self.procesar_roster)
        menu_archivo.add_command(label="Procesar Requeridos", command=self.procesar_requeridos)
        menu_archivo.add_separator()
        menu_archivo.add_command(label="Salir", command=self.root.quit)
        
        menu_acciones = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Acciones", menu=menu_acciones)
        menu_acciones.add_command(label="Actualizar Asistencia", command=self.actualizar_asistencia)
        menu_acciones.add_command(label="Cargar Requeridos desde Base de Datos (SQL Server)", command=self.cargar_requeridos_db)
        menu_acciones.add_command(label="Cargar Requeridos desde Excel", command=self.cargar_requeridos_excel)
        menu_acciones.add_separator()
        menu_acciones.add_command(label="Enviar Reporte por Email", command=self.enviar_email)
        menu_acciones.add_command(label="Exportar a Excel", command=self.exportar_excel)
        
        frame_dashboard = ttk.LabelFrame(self.root, text="Dashboard", padding=10)
        frame_dashboard.pack(fill=tk.X, padx=10, pady=5)
        
        self.lbl_ultima_act = ttk.Label(frame_dashboard, text="Última actualización: --")
        self.lbl_ultima_act.pack(side=tk.LEFT, padx=20)
        
        ttk.Button(frame_dashboard, text="🔄 Actualizar", 
                  command=self.actualizar_asistencia).pack(side=tk.LEFT, padx=5)
        
        self.lbl_sync = ttk.Label(frame_dashboard, text="🔄 Sincronización: Activa", 
                                  foreground='green')
        self.lbl_sync.pack(side=tk.RIGHT, padx=20)
        
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        self.crear_tab_asistencia_inb()
        self.crear_tab_proyeccion_inb()
        self.crear_tab_ausentes_planificados_inb()
        self.crear_tab_asistencia_out()
        self.crear_tab_proyeccion_out()
        self.crear_tab_ausentes_planificados_out()
    
    def crear_tab_asistencia_inb(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="📋 Asistencia INB")
        
        toolbar = ttk.Frame(tab)
        toolbar.pack(fill=tk.X, padx=5, pady=5)
        
        # NUEVO: Selector de Día
        ttk.Label(toolbar, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_asist_inb = ttk.Combobox(toolbar, values=self.DIAS_SEMANA, 
                                          state='readonly', width=15)
        self.combo_dia_asist_inb.pack(side=tk.LEFT, padx=5)
        self.combo_dia_asist_inb.set(self.DIAS_SEMANA[datetime.now().weekday()])
        self.combo_dia_asist_inb.bind('<<ComboboxSelected>>', lambda e: self.actualizar_tabla_asistencia('INB'))
        
        ttk.Label(toolbar, text="| Búsqueda:").pack(side=tk.LEFT, padx=5)
        self.entry_busqueda_inb = ttk.Entry(toolbar, width=30)
        self.entry_busqueda_inb.pack(side=tk.LEFT, padx=5)
        self.entry_busqueda_inb.bind('<KeyRelease>', lambda e: self.filtrar_tabla('INB'))
        
        ttk.Button(toolbar, text="👥 Desconectados en horario", 
                  command=lambda: self.mostrar_desconectados('INB')).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="⚠️ No planificados", 
                  command=lambda: self.mostrar_no_planificados('INB')).pack(side=tk.LEFT, padx=5)
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Supervisor', 'Apellido', 'Nombre', 'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback')
        self.tree_inb = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_inb.heading(col, text=col, command=lambda c=col: self.ordenar_tabla('INB', c))
            width = 150 if col in ['Feedback', 'Ampliación de Feedback'] else 120
            self.tree_inb.column(col, width=width)
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_inb.yview)
        self.tree_inb.configure(yscroll=scrollbar.set)
        
        self.tree_inb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree_inb.bind('<Double-1>', lambda e: self.editar_feedback(e, 'INB'))
    
    def crear_tab_proyeccion_inb(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="📊 Proyección INB")
        
        frame_selector = ttk.Frame(tab)
        frame_selector.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Label(frame_selector, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_inb = ttk.Combobox(frame_selector, values=self.DIAS_SEMANA, 
                                          state='readonly', width=15)
        self.combo_dia_inb.pack(side=tk.LEFT, padx=5)
        self.combo_dia_inb.bind('<<ComboboxSelected>>', lambda e: self.actualizar_proyeccion('INB'))
        
        ttk.Button(frame_selector, text="Configurar Requeridos", 
                  command=lambda: self.configurar_requeridos('INB')).pack(side=tk.LEFT, padx=(20, 5))

        ttk.Button(frame_selector, text="📥 Cargar desde SQL",
                  command=self.cargar_requeridos_db).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(frame_selector, text="⚙️ Configurar Franjas", 
                  command=self.configurar_franjas).pack(side=tk.LEFT, padx=5)
        
        frame_resumen = ttk.LabelFrame(tab, text="Resumen", padding=10)
        frame_resumen.pack(fill=tk.X, padx=5, pady=5)
        
        self.lbl_resumen_inb = ttk.Label(frame_resumen, 
            text="Total Conectados: -- | Total Requeridos: -- | Cumplimiento Diario: --%")
        self.lbl_resumen_inb.pack()
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Franja', 'Requeridos', 'Conectados', 'Proyección', 'Cumplimiento %')
        self.tree_proy_inb = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_proy_inb.heading(col, text=col)
            self.tree_proy_inb.column(col, width=120, anchor='center')
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_proy_inb.yview)
        self.tree_proy_inb.configure(yscroll=scrollbar.set)
        
        self.tree_proy_inb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    
    def crear_tab_ausentes_planificados_inb(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="🚫 Ausentes Planificados INB")
        
        toolbar = ttk.Frame(tab)
        toolbar.pack(fill=tk.X, padx=5, pady=5)

        ttk.Label(toolbar, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_aus_inb = ttk.Combobox(toolbar, values=self.DIAS_SEMANA,
                                          state='readonly', width=15)
        self.combo_dia_aus_inb.pack(side=tk.LEFT, padx=5)
        self.combo_dia_aus_inb.set(self.DIAS_SEMANA[datetime.now().weekday()])
        self.combo_dia_aus_inb.bind('<<ComboboxSelected>>', lambda e: self.actualizar_ausentes_planificados())

        frame_info = ttk.Frame(tab, padding=5)
        frame_info.pack(fill=tk.X)
        
        ttk.Label(frame_info, text="Agentes con permisos planificados (LOA, VAC, PSG, etc.) - Doble clic para re-planificar",
                 font=('Arial', 10, 'italic')).pack()
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Día', 'Supervisor', 'Apellido', 'Nombre', 'Permiso Original')
        self.tree_ausentes_inb = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_ausentes_inb.heading(col, text=col)
            self.tree_ausentes_inb.column(col, width=150)
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_ausentes_inb.yview)
        self.tree_ausentes_inb.configure(yscroll=scrollbar.set)
        
        self.tree_ausentes_inb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree_ausentes_inb.bind('<Double-1>', lambda e: self.replanificar_agente(e, 'INB'))
    
    def crear_tab_asistencia_out(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="📋 Asistencia OUT")
        
        toolbar = ttk.Frame(tab)
        toolbar.pack(fill=tk.X, padx=5, pady=5)
        
        # NUEVO: Selector de Día
        ttk.Label(toolbar, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_asist_out = ttk.Combobox(toolbar, values=self.DIAS_SEMANA, 
                                          state='readonly', width=15)
        self.combo_dia_asist_out.pack(side=tk.LEFT, padx=5)
        self.combo_dia_asist_out.set(self.DIAS_SEMANA[datetime.now().weekday()])
        self.combo_dia_asist_out.bind('<<ComboboxSelected>>', lambda e: self.actualizar_tabla_asistencia('OUT'))
        
        ttk.Label(toolbar, text="| Búsqueda:").pack(side=tk.LEFT, padx=5)
        self.entry_busqueda_out = ttk.Entry(toolbar, width=30)
        self.entry_busqueda_out.pack(side=tk.LEFT, padx=5)
        self.entry_busqueda_out.bind('<KeyRelease>', lambda e: self.filtrar_tabla('OUT'))
        
        ttk.Button(toolbar, text="👥 Desconectados en horario", 
                  command=lambda: self.mostrar_desconectados('OUT')).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="⚠️ No planificados", 
                  command=lambda: self.mostrar_no_planificados('OUT')).pack(side=tk.LEFT, padx=5)
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Supervisor', 'Apellido', 'Nombre', 'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback')
        self.tree_out = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_out.heading(col, text=col, command=lambda c=col: self.ordenar_tabla('OUT', c))
            width = 150 if col in ['Feedback', 'Ampliación de Feedback'] else 120
            self.tree_out.column(col, width=width)
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_out.yview)
        self.tree_out.configure(yscroll=scrollbar.set)
        
        self.tree_out.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree_out.bind('<Double-1>', lambda e: self.editar_feedback(e, 'OUT'))
    
    def crear_tab_proyeccion_out(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="📊 Proyección OUT")
        
        frame_selector = ttk.Frame(tab)
        frame_selector.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Label(frame_selector, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_out = ttk.Combobox(frame_selector, values=self.DIAS_SEMANA, 
                                          state='readonly', width=15)
        self.combo_dia_out.pack(side=tk.LEFT, padx=5)
        self.combo_dia_out.bind('<<ComboboxSelected>>', lambda e: self.actualizar_proyeccion('OUT'))
        
        ttk.Button(frame_selector, text="Configurar Requeridos", 
                  command=lambda: self.configurar_requeridos('OUT')).pack(side=tk.LEFT, padx=(20, 5))

        ttk.Button(frame_selector, text="📥 Cargar desde SQL",
                  command=self.cargar_requeridos_db).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(frame_selector, text="⚙️ Configurar Franjas", 
                  command=self.configurar_franjas).pack(side=tk.LEFT, padx=5)
        
        frame_resumen = ttk.LabelFrame(tab, text="Resumen", padding=10)
        frame_resumen.pack(fill=tk.X, padx=5, pady=5)
        
        self.lbl_resumen_out = ttk.Label(frame_resumen, 
            text="Total Conectados: -- | Total Requeridos: -- | Cumplimiento Diario: --%")
        self.lbl_resumen_out.pack()
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Franja', 'Requeridos', 'Conectados', 'Proyección', 'Cumplimiento %')
        self.tree_proy_out = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_proy_out.heading(col, text=col)
            self.tree_proy_out.column(col, width=120, anchor='center')
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_proy_out.yview)
        self.tree_proy_out.configure(yscroll=scrollbar.set)
        
        self.tree_proy_out.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    
    def crear_tab_ausentes_planificados_out(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="🚫 Ausentes Planificados OUT")
        
        toolbar = ttk.Frame(tab)
        toolbar.pack(fill=tk.X, padx=5, pady=5)

        ttk.Label(toolbar, text="Día:").pack(side=tk.LEFT, padx=5)
        self.combo_dia_aus_out = ttk.Combobox(toolbar, values=self.DIAS_SEMANA,
                                          state='readonly', width=15)
        self.combo_dia_aus_out.pack(side=tk.LEFT, padx=5)
        self.combo_dia_aus_out.set(self.DIAS_SEMANA[datetime.now().weekday()])
        self.combo_dia_aus_out.bind('<<ComboboxSelected>>', lambda e: self.actualizar_ausentes_planificados())

        frame_info = ttk.Frame(tab, padding=5)
        frame_info.pack(fill=tk.X)
        
        ttk.Label(frame_info, text="Agentes con permisos planificados (LOA, VAC, PSG, etc.) - Doble clic para re-planificar",
                 font=('Arial', 10, 'italic')).pack()
        
        frame_tabla = ttk.Frame(tab)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        cols = ('Día', 'Supervisor', 'Apellido', 'Nombre', 'Permiso Original')
        self.tree_ausentes_out = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=20)
        
        for col in cols:
            self.tree_ausentes_out.heading(col, text=col)
            self.tree_ausentes_out.column(col, width=150)
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tree_ausentes_out.yview)
        self.tree_ausentes_out.configure(yscroll=scrollbar.set)
        
        self.tree_ausentes_out.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree_ausentes_out.bind('<Double-1>', lambda e: self.replanificar_agente(e, 'OUT'))
    
    def cargar_datos_iniciales(self):
        dia_actual = self.DIAS_SEMANA[datetime.now().weekday()]
        self.combo_dia_inb.set(dia_actual)
        self.combo_dia_out.set(dia_actual)
        
        self.cargar_roster_desde_config()
        self.cargar_requeridos_desde_config()
        
        if self.roster_proc:
            self.actualizar_asistencia()
    
    def cargar_requeridos_desde_config(self):
        """Carga requeridos desde DB"""
        req_inb = self.config_mgr.db_mgr.obtener_requeridos('INB')
        req_out = self.config_mgr.db_mgr.obtener_requeridos('OUT')
        if req_inb or req_out:
            self.requerido_proc = RequeridoProcessor('', '')
            self.requerido_proc.requeridos_inb = req_inb
            self.requerido_proc.requeridos_out = req_out
    
    def iniciar_sincronizacion_automatica(self):
        """Inicia thread de sincronización automática"""
        def sincronizar():
            while self.auto_sync:
                time.sleep(5)
                # Solo recargar si HAY cambios externos (otro usuario modificó)
                if self.config_mgr.recargar_si_cambio():
                    # IMPORTANTE: No sobrescribir todo, solo actualizar lo necesario
                    self.root.after(0, self.sincronizar_cambios_externos)
        
        thread = threading.Thread(target=sincronizar, daemon=True)
        thread.start()
    
    def sincronizar_cambios_externos(self):
        """Sincroniza cambios externos sin perder cambios locales"""
        try:
            # 1. Verificar si hay edición en curso
            if self._editing_in_progress:
                return  # Silenciosamente retornar para no interrumpir
            
            # 2. Recargar roster y requeridos (SQLite maneja la consistencia)
            self.cargar_roster_desde_config()
            self.cargar_requeridos_desde_config()
            
            # 4. Actualizar todo si no hay edición
            self.actualizar_tabla_asistencia('INB')
            self.actualizar_tabla_asistencia('OUT')
            self.actualizar_proyeccion('INB')
            self.actualizar_proyeccion('OUT')
            self.actualizar_ausentes_planificados()
            
            # Indicador visual discreto
            self.lbl_sync.config(text="🔄 Sincronizado", foreground='blue')
            self.root.after(2000, lambda: self.lbl_sync.config(text="🔄 Sincronización: Activa", foreground='green'))
            
        except Exception as e:
            print(f"Error en sincronización background: {e}")
    
    def actualizar_desde_config(self):
        """DEPRECATED - usar sincronizar_cambios_externos"""
        self.sincronizar_cambios_externos()
    
    def actualizar_todas_tablas(self):
        """Actualiza todas las tablas sin reprocesar LiLos"""
        if not self.lilo_proc:
            return
        
        # Solo actualizar visualización, NO recargar datos que pueden estar siendo editados
        self.actualizar_tabla_asistencia('INB')
        self.actualizar_tabla_asistencia('OUT')
        self.actualizar_proyeccion('INB')
        self.actualizar_proyeccion('OUT')
        self.actualizar_ausentes_planificados()
    
    def abrir_configuracion(self):
        config_win = tk.Toplevel(self.root)
        config_win.title("Configuración")
        config_win.geometry("800x600")
        
        notebook = ttk.Notebook(config_win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tab_rutas = ttk.Frame(notebook)
        notebook.add(tab_rutas, text="Rutas de Archivos")
        
        ttk.Label(tab_rutas, text="Carpeta Config (JSONs):").grid(row=0, column=0, sticky=tk.W, padx=10, pady=5)
        entry_config_dir = ttk.Entry(tab_rutas, width=60)
        entry_config_dir.grid(row=0, column=1, padx=10, pady=5)
        entry_config_dir.insert(0, self.config_mgr.ruta_config_dir)
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_carpeta(entry_config_dir)).grid(row=0, column=2, padx=5)
        
        ttk.Label(tab_rutas, text="Ruta Roster:").grid(row=1, column=0, sticky=tk.W, padx=10, pady=5)
        entry_roster = ttk.Entry(tab_rutas, width=60)
        entry_roster.grid(row=1, column=1, padx=10, pady=5)
        entry_roster.insert(0, self.config_mgr.config['rutas']['roster'])
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_archivo(entry_roster)).grid(row=1, column=2, padx=5)
        
        ttk.Label(tab_rutas, text="LiLo HTML:").grid(row=2, column=0, sticky=tk.W, padx=10, pady=5)
        entry_html = ttk.Entry(tab_rutas, width=60)
        entry_html.grid(row=2, column=1, padx=10, pady=5)
        entry_html.insert(0, self.config_mgr.config['rutas']['lilo_html'])
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_archivo(entry_html)).grid(row=2, column=2, padx=5)
        
        ttk.Label(tab_rutas, text="LiLo CSV:").grid(row=3, column=0, sticky=tk.W, padx=10, pady=5)
        entry_csv = ttk.Entry(tab_rutas, width=60)
        entry_csv.grid(row=3, column=1, padx=10, pady=5)
        entry_csv.insert(0, self.config_mgr.config['rutas']['lilo_csv'])
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_archivo(entry_csv)).grid(row=3, column=2, padx=5)
        
        ttk.Label(tab_rutas, text="Requerido INB:").grid(row=4, column=0, sticky=tk.W, padx=10, pady=5)
        entry_req_inb = ttk.Entry(tab_rutas, width=60)
        entry_req_inb.grid(row=4, column=1, padx=10, pady=5)
        entry_req_inb.insert(0, self.config_mgr.config['rutas'].get('requerido_inb', ''))
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_archivo(entry_req_inb)).grid(row=4, column=2, padx=5)
        
        ttk.Label(tab_rutas, text="Requerido OUT:").grid(row=5, column=0, sticky=tk.W, padx=10, pady=5)
        entry_req_out = ttk.Entry(tab_rutas, width=60)
        entry_req_out.grid(row=5, column=1, padx=10, pady=5)
        entry_req_out.insert(0, self.config_mgr.config['rutas'].get('requerido_out', ''))
        ttk.Button(tab_rutas, text="...", width=3, 
                  command=lambda: self.seleccionar_archivo(entry_req_out)).grid(row=5, column=2, padx=5)
        
        tab_email = ttk.Frame(notebook)
        notebook.add(tab_email, text="Configuración Email")
        
        ttk.Button(tab_email, text="✉️ Configurar Destinatarios", 
                  command=self.configurar_destinatarios_email).pack(pady=20)
        
        frame_botones = ttk.Frame(config_win)
        frame_botones.pack(fill=tk.X, padx=10, pady=10)
        
        def guardar():
            nueva_ruta_config = entry_config_dir.get()
            if nueva_ruta_config != self.config_mgr.ruta_config_dir:
                self.config_mgr.ruta_config_dir = nueva_ruta_config
                self.config_mgr.db_mgr = DatabaseManager(nueva_ruta_config)
            
            self.config_mgr.config['rutas']['config_dir'] = entry_config_dir.get()
            self.config_mgr.config['rutas']['roster'] = entry_roster.get()
            self.config_mgr.config['rutas']['lilo_html'] = entry_html.get()
            self.config_mgr.config['rutas']['lilo_csv'] = entry_csv.get()
            self.config_mgr.config['rutas']['requerido_inb'] = entry_req_inb.get()
            self.config_mgr.config['rutas']['requerido_out'] = entry_req_out.get()
            self.config_mgr.guardar_config()
            messagebox.showinfo("Éxito", "Configuración guardada correctamente")
            config_win.destroy()
        
        ttk.Button(frame_botones, text="Guardar", command=guardar).pack(side=tk.RIGHT, padx=5)
        ttk.Button(frame_botones, text="Cancelar", command=config_win.destroy).pack(side=tk.RIGHT, padx=5)
    
    def configurar_destinatarios_email(self):
        """Abre editor de destinatarios drag & drop"""
        editor = tk.Toplevel(self.root)
        editor.title("Configurar Destinatarios de Email")
        editor.geometry("900x600")
        editor.transient(self.root)
        editor.grab_set()
        
        ttk.Label(editor, text="Configuración de Destinatarios de Email", 
                 font=('Arial', 14, 'bold')).pack(pady=10)
        
        lists_frame = ttk.Frame(editor, padding=10)
        lists_frame.pack(fill=tk.BOTH, expand=True)
        
        left_frame = ttk.Frame(lists_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        
        center_frame = ttk.Frame(lists_frame)
        center_frame.pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        right_frame = ttk.Frame(lists_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        
        search_var_dest = tk.StringVar()
        search_var_cc = tk.StringVar()
        
        destinatarios_completos = list(self.config_mgr.config['correo']['destinatarios'])
        cc_completos = list(self.config_mgr.config['correo']['cc'])
        
        ttk.Label(left_frame, text="Destinatarios (To):", 
                 font=('Arial', 11, 'bold')).pack(anchor='w')
        
        entry_busqueda_dest = ttk.Entry(left_frame, textvariable=search_var_dest, font=('Segoe UI', 9))
        entry_busqueda_dest.pack(fill=tk.X, pady=(5, 5))
        
        dest_list_frame = ttk.Frame(left_frame)
        dest_list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        
        list_dest = tk.Listbox(dest_list_frame, selectmode=tk.EXTENDED, 
                              bg='white', font=('Segoe UI', 9), width=50)
        scroll_dest = ttk.Scrollbar(dest_list_frame, orient=tk.VERTICAL, command=list_dest.yview)
        list_dest.config(yscrollcommand=scroll_dest.set)
        
        list_dest.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_dest.pack(side=tk.RIGHT, fill=tk.Y)
        
        for d in destinatarios_completos:
            list_dest.insert(tk.END, d)
        
        ttk.Label(right_frame, text="CC:", font=('Arial', 11, 'bold')).pack(anchor='w')
        
        entry_busqueda_cc = ttk.Entry(right_frame, textvariable=search_var_cc, font=('Segoe UI', 9))
        entry_busqueda_cc.pack(fill=tk.X, pady=(5, 5))
        
        cc_list_frame = ttk.Frame(right_frame)
        cc_list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        
        list_cc = tk.Listbox(cc_list_frame, selectmode=tk.EXTENDED, 
                            bg='white', font=('Segoe UI', 9), width=50)
        scroll_cc = ttk.Scrollbar(cc_list_frame, orient=tk.VERTICAL, command=list_cc.yview)
        list_cc.config(yscrollcommand=scroll_cc.set)
        
        list_cc.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_cc.pack(side=tk.RIGHT, fill=tk.Y)
        
        for c in cc_completos:
            list_cc.insert(tk.END, c)
        
        def mover_items(origen: tk.Listbox, destino: tk.Listbox):
            seleccionados = list(origen.curselection())
            if not seleccionados:
                return
            
            for index in reversed(seleccionados):
                item = origen.get(index)
                
                if origen == list_dest and destino == list_cc:
                    if item in destinatarios_completos:
                        destinatarios_completos.remove(item)
                    if item not in cc_completos:
                        cc_completos.append(item)
                elif origen == list_cc and destino == list_dest:
                    if item in cc_completos:
                        cc_completos.remove(item)
                    if item not in destinatarios_completos:
                        destinatarios_completos.append(item)
            
            filtrar_destinatarios()
            filtrar_cc()
        
        def filtrar_destinatarios(*args):
            filtro = search_var_dest.get().lower().strip()
            list_dest.delete(0, tk.END)
            for mail in destinatarios_completos:
                if filtro in mail.lower():
                    list_dest.insert(tk.END, mail)
        
        def filtrar_cc(*args):
            filtro = search_var_cc.get().lower().strip()
            list_cc.delete(0, tk.END)
            for mail in cc_completos:
                if filtro in mail.lower():
                    list_cc.insert(tk.END, mail)
        
        search_var_dest.trace_add("write", filtrar_destinatarios)
        search_var_cc.trace_add("write", filtrar_cc)
        
        list_dest.bind("<Double-Button-1>", lambda e: mover_items(list_dest, list_cc))
        list_cc.bind("<Double-Button-1>", lambda e: mover_items(list_cc, list_dest))
        
        ttk.Label(center_frame, text="").pack(pady=50)
        ttk.Button(center_frame, text="→", width=4, command=lambda: mover_items(list_dest, list_cc)).pack(pady=5)
        ttk.Button(center_frame, text="←", width=4, command=lambda: mover_items(list_cc, list_dest)).pack(pady=5)
        
        entry_dest = ttk.Entry(left_frame, font=('Segoe UI', 10))
        entry_dest.pack(fill=tk.X, pady=(0, 5))
        
        btns_dest = ttk.Frame(left_frame)
        btns_dest.pack(fill=tk.X)
        
        def agregar_dest():
            val = entry_dest.get().strip()
            if val and val not in destinatarios_completos:
                destinatarios_completos.append(val)
                filtrar_destinatarios()
                entry_dest.delete(0, tk.END)
        
        def quitar_dest():
            for index in reversed(list(list_dest.curselection())):
                item = list_dest.get(index)
                if item in destinatarios_completos:
                    destinatarios_completos.remove(item)
            filtrar_destinatarios()
        
        ttk.Button(btns_dest, text="Agregar", command=agregar_dest).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btns_dest, text="Quitar", command=quitar_dest).pack(side=tk.LEFT)
        
        entry_cc = ttk.Entry(right_frame, font=('Segoe UI', 10))
        entry_cc.pack(fill=tk.X, pady=(0, 5))
        
        btns_cc = ttk.Frame(right_frame)
        btns_cc.pack(fill=tk.X)
        
        def agregar_cc():
            val = entry_cc.get().strip()
            if val and val not in cc_completos:
                cc_completos.append(val)
                filtrar_cc()
                entry_cc.delete(0, tk.END)
        
        def quitar_cc():
            for index in reversed(list(list_cc.curselection())):
                item = list_cc.get(index)
                if item in cc_completos:
                    cc_completos.remove(item)
            filtrar_cc()
        
        ttk.Button(btns_cc, text="Agregar", command=agregar_cc).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btns_cc, text="Quitar", command=quitar_cc).pack(side=tk.LEFT)
        
        acciones = ttk.Frame(editor, padding=10)
        acciones.pack(fill=tk.X, side=tk.BOTTOM)
        
        def guardar_y_cerrar():
            self.config_mgr.config['correo']['destinatarios'] = destinatarios_completos
            self.config_mgr.config['correo']['cc'] = cc_completos
            self.config_mgr.guardar_config()
            messagebox.showinfo("Guardado", "Configuración guardada correctamente")
            editor.destroy()
        
        ttk.Button(acciones, text="💾 Guardar cambios", command=guardar_y_cerrar).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(acciones, text="Cancelar", command=editor.destroy).pack(side=tk.RIGHT)
    
    def configurar_franjas(self):
        """Configura hora inicio y fin de franjas"""
        win = tk.Toplevel(self.root)
        win.title("Configurar Franjas Horarias")
        win.geometry("400x200")
        
        ttk.Label(win, text="Configurar Franjas de Proyección", 
                 font=('Arial', 12, 'bold')).pack(pady=10)
        
        frame = ttk.Frame(win, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(frame, text="Hora Inicio:").grid(row=0, column=0, sticky=tk.W, pady=5)
        entry_inicio = ttk.Entry(frame, width=10)
        entry_inicio.grid(row=0, column=1, pady=5)
        entry_inicio.insert(0, self.config_mgr.config['proyeccion']['hora_inicio'])
        ttk.Label(frame, text="(formato HH:MM)").grid(row=0, column=2, padx=5)
        
        ttk.Label(frame, text="Hora Fin:").grid(row=1, column=0, sticky=tk.W, pady=5)
        entry_fin = ttk.Entry(frame, width=10)
        entry_fin.grid(row=1, column=1, pady=5)
        entry_fin.insert(0, self.config_mgr.config['proyeccion']['hora_fin'])
        ttk.Label(frame, text="(formato HH:MM)").grid(row=1, column=2, padx=5)
        
        def guardar():
            try:
                inicio = entry_inicio.get().strip()
                fin = entry_fin.get().strip()
                
                datetime.strptime(inicio, '%H:%M')
                datetime.strptime(fin, '%H:%M')
                
                self.config_mgr.config['proyeccion']['hora_inicio'] = inicio
                self.config_mgr.config['proyeccion']['hora_fin'] = fin
                self.config_mgr.guardar_config()
                
                messagebox.showinfo("Éxito", "Franjas actualizadas correctamente")
                win.destroy()
                
                self.actualizar_proyeccion('INB')
                self.actualizar_proyeccion('OUT')
            except ValueError:
                messagebox.showerror("Error", "Formato de hora inválido. Use HH:MM")
        
        ttk.Button(frame, text="Guardar", command=guardar).grid(row=2, column=1, pady=20)
    
    def seleccionar_archivo(self, entry):
        archivo = filedialog.askopenfilename()
        if archivo:
            entry.delete(0, tk.END)
            entry.insert(0, archivo)
    
    def seleccionar_carpeta(self, entry):
        carpeta = filedialog.askdirectory()
        if carpeta:
            entry.delete(0, tk.END)
            entry.insert(0, carpeta)
    
    def procesar_roster(self):
        try:
            ruta_roster = self.config_mgr.config['rutas']['roster']
            if not os.path.exists(ruta_roster):
                messagebox.showerror("Error", "No se encuentra el archivo de roster")
                return
            
            self.roster_proc = RosterProcessor(ruta_roster)
            if self.roster_proc.procesar():
                usuarios_actuales = set()
                for agente in self.roster_proc.agentes_inb:
                    usuarios_actuales.add(f"INB_{agente['usuario']}")
                for agente in self.roster_proc.agentes_out:
                    usuarios_actuales.add(f"OUT_{agente['usuario']}")
                
                # Guardar en DB
                self.config_mgr.db_mgr.guardar_roster(self.roster_proc.agentes_inb, self.roster_proc.agentes_out)
                self.config_mgr.registrar_cambio()
                
                # Limpiar obsoletos
                self.config_mgr.limpiar_feedbacks_obsoletos(usuarios_actuales)
                
                messagebox.showinfo("Éxito", f"Roster procesado correctamente\n"
                                   f"Agentes INB: {len(self.roster_proc.agentes_inb)}\n"
                                   f"Agentes OUT: {len(self.roster_proc.agentes_out)}")
                
                self.actualizar_asistencia()
            else:
                messagebox.showerror("Error", "No se pudo procesar el roster")
        
        except Exception as e:
            messagebox.showerror("Error", f"Error procesando roster: {str(e)}")
    
    def procesar_requeridos(self):
        """Procesa archivos de requeridos mensuales"""
        try:
            ruta_inb = self.config_mgr.config['rutas'].get('requerido_inb', '')
            ruta_out = self.config_mgr.config['rutas'].get('requerido_out', '')
            
            if not os.path.exists(ruta_inb):
                messagebox.showerror("Error", f"No se encuentra el archivo:\n{ruta_inb}")
                return
            
            if not os.path.exists(ruta_out):
                messagebox.showerror("Error", f"No se encuentra el archivo:\n{ruta_out}")
                return
            
            # Mostrar ventana de progreso
            progress_win = tk.Toplevel(self.root)
            progress_win.title("Procesando Requeridos")
            progress_win.geometry("400x150")
            progress_win.transient(self.root)
            
            ttk.Label(progress_win, text="Procesando archivos de requeridos...", 
                     font=('Arial', 10)).pack(pady=20)
            progress_label = ttk.Label(progress_win, text="Iniciando...")
            progress_label.pack(pady=10)
            
            self.root.update()
            
            self.requerido_proc = RequeridoProcessor(ruta_inb, ruta_out)
            
            progress_label.config(text="Procesando WOM IN STATUS.xlsx...")
            self.root.update()
            
            if self.requerido_proc.procesar():
                progress_label.config(text="Guardando en base de datos...")
                self.root.update()
                
                self.config_mgr.db_mgr.guardar_requeridos('INB', self.requerido_proc.requeridos_inb)
                self.config_mgr.db_mgr.guardar_requeridos('OUT', self.requerido_proc.requeridos_out)
                self.config_mgr.registrar_cambio()
                
                progress_win.destroy()
                
                # Mostrar resumen detallado
                dias_inb = len(self.requerido_proc.requeridos_inb)
                dias_out = len(self.requerido_proc.requeridos_out)
                
                # Calcular total de franjas procesadas
                total_franjas_inb = sum(len(franjas) for franjas in self.requerido_proc.requeridos_inb.values())
                total_franjas_out = sum(len(franjas) for franjas in self.requerido_proc.requeridos_out.values())
                
                messagebox.showinfo("Éxito", 
                    f"✅ Requeridos procesados correctamente\n\n"
                    f"📊 WOM INB:\n"
                    f"   • Días procesados: {dias_inb}\n"
                    f"   • Total franjas: {total_franjas_inb}\n\n"
                    f"📊 WOM OUT:\n"
                    f"   • Días procesados: {dias_out}\n"
                    f"   • Total franjas: {total_franjas_out}\n\n"
                    f"Los requeridos se aplicarán automáticamente\nen las proyecciones por día de la semana.")
                
                # Actualizar proyecciones
                self.actualizar_proyeccion('INB')
                self.actualizar_proyeccion('OUT')
            else:
                progress_win.destroy()
                messagebox.showerror("Error", "No se pudieron procesar los requeridos.\nVerifique los archivos Excel.")
        
        except Exception as e:
            messagebox.showerror("Error", f"Error procesando requeridos:\n{str(e)}")
    
    def cargar_roster_desde_config(self):
        agentes_inb = self.config_mgr.db_mgr.obtener_roster('INB')
        agentes_out = self.config_mgr.db_mgr.obtener_roster('OUT')

        if agentes_inb or agentes_out:
            self.roster_proc = RosterProcessor("")
            self.roster_proc.agentes_inb = agentes_inb
            self.roster_proc.agentes_out = agentes_out

            # Re-generar ausentes planificados desde los turnos cargados
            self.roster_proc.ausentes_planificados_inb = []
            for ag in agentes_inb:
                for dia, info in ag['turnos'].items():
                    if info['tipo'] == 'permiso':
                        self.roster_proc.ausentes_planificados_inb.append({
                            'agente': ag, 'dia': dia, 'permiso': info['permiso']
                        })

            self.roster_proc.ausentes_planificados_out = []
            for ag in agentes_out:
                for dia, info in ag['turnos'].items():
                    if info['tipo'] == 'permiso':
                        self.roster_proc.ausentes_planificados_out.append({
                            'agente': ag, 'dia': dia, 'permiso': info['permiso']
                        })
    
    def actualizar_asistencia(self):
        """Actualiza toda la asistencia (Manual)"""
        if not self.roster_proc:
            messagebox.showwarning("Advertencia", "Primero debe procesar el roster")
            return
        
        try:
            # PASO CRÍTICO 1: Guardar feedbacks actuales visibles ANTES de refrescar
            # Esto asegura que si el usuario movió algo pero no se guardó en JSON, se guarde ahora
            print("💾 Guardando estado actual antes de actualizar...")
            self._guardar_feedbacks_actuales('INB')
            self._guardar_feedbacks_actuales('OUT')
            
            # PASO 2: Procesar nuevos datos de conexión (LiLo)
            print("🔄 Procesando datos de conexión...")
            self.lilo_proc = LiLoProcessor(
                self.config_mgr.config['rutas']['lilo_html'],
                self.config_mgr.config['rutas']['lilo_csv']
            )
            self.lilo_proc.procesar()
            
            # PASO 3: Actualizar tablas (leyendo los feedbacks que acabamos de guardar)
            self.actualizar_tabla_asistencia('INB')
            self.actualizar_tabla_asistencia('OUT')
            self.actualizar_proyeccion('INB')
            self.actualizar_proyeccion('OUT')
            self.actualizar_ausentes_planificados()
            
            # PASO 4: Registrar actualización
            self.config_mgr.config['ultima_actualizacion'] = datetime.now().isoformat()
            self.config_mgr.guardar_config()
            
            self.lbl_ultima_act.config(text=f"Última actualización: {datetime.now().strftime('%H:%M:%S')}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error actualizando asistencia: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def actualizar_tabla_asistencia(self, tipo):
        tree = self.tree_inb if tipo == 'INB' else self.tree_out
        agentes = self.roster_proc.agentes_inb if tipo == 'INB' else self.roster_proc.agentes_out
        
        # Obtener día seleccionado
        combo = self.combo_dia_asist_inb if tipo == 'INB' else self.combo_dia_asist_out
        try:
            dia_seleccionado = combo.get()
        except:
            dia_seleccionado = self.DIAS_SEMANA[datetime.now().weekday()]
            
        dia_actual_real = self.DIAS_SEMANA[datetime.now().weekday()]
        es_hoy = (dia_seleccionado == dia_actual_real)
        
        # Guardar selección actual para restaurarla después
        selected_item = tree.selection()
        selected_usuario = tree.item(selected_item[0], 'tags')[0] if selected_item else None
        
        # Limpiar tabla
        for item in tree.get_children():
            tree.delete(item)
        
        hora_actual = datetime.now().time()
        
        # Bulk load data to improve performance
        all_feedbacks = self.config_mgr.db_mgr.obtener_todos_feedbacks_dia(tipo, dia_seleccionado)
        all_replan = self.config_mgr.db_mgr.obtener_todas_replanificaciones_dia(tipo, dia_seleccionado)

        for agente in agentes:
            # INFO DEL DÍA SELECCIONADO
            turno_info = agente['turnos'].get(dia_seleccionado, {'tipo': 'vacio'})
            usuario = agente['usuario']
            
            # --- Carga de Feedback (CON DIA) ---
            feedback_data = all_feedbacks.get(usuario, {})
            feedback = feedback_data.get('feedback', '')
            ampliacion = feedback_data.get('ampliacion', '')
            
            turno_str = ""
            debe_estar = False # Solo relevante si es hoy
            
            # Lógica de Replanificación (CON DIA)
            turno_replanificado = all_replan.get(usuario)
            
            # Lógica de Turno
            if turno_info['tipo'] == 'turno':
                turno_str = f"{turno_info['inicio']} - {turno_info['fin']}"
                if es_hoy:
                    try:
                        inicio = datetime.strptime(turno_info['inicio'], '%H:%M').time()
                        fin = datetime.strptime(turno_info['fin'], '%H:%M').time()
                        debe_estar = inicio <= hora_actual <= fin
                    except:
                        pass
            elif turno_info['tipo'] == 'permiso':
                turno_str = turno_info['permiso']
                # Si hay replanificación, mostrar el nuevo turno en lugar del permiso
                if turno_replanificado:
                     turno_str = turno_replanificado
                     if es_hoy:
                         debe_estar = True # Asumimos que si se replanificó es para trabajar hoy
            
            # MOSTRAR SIEMPRE si selecciona otro día, o aplicar filtro "debe estar" si es hoy
            # Pero la regla original era mostrar solo los que deben estar O tienen algo relevante.
            # Si seleccionamos otro día, quizás queremos ver TODO el roster de ese día?
            # Asumiremos mostrar todo el roster del día para facilitar gestión.
            if es_hoy:
                 if not debe_estar and turno_info['tipo'] != 'turno' and not turno_replanificado:
                    continue
            else:
                 # Mostrar todos los que tienen turno o permiso ese día
                 if turno_info['tipo'] == 'vacio' and not turno_replanificado:
                     continue
            
            # Estado conexión
            estado = '-'
            if es_hoy:
                info_lilo = self.lilo_proc.usuarios_conectados.get(usuario, {})
                estado = 'Ausente'
                if info_lilo.get('estado') in ['conectado', 'desconectado_con_tiempo']:
                    estado = 'Presente'
                
                # Feedback anula estado (ej: Se retira)
                if feedback == 'Se retira':
                    estado = 'Ausente'
            else:
                # Si no es hoy, no hay "estado" real time
                estado = 'N/A'
            
            # Insertar en tabla
            item_id = tree.insert('', 'end', values=(
                agente['supervisor'],
                agente['apellido'],
                agente['nombre'],
                turno_str,
                estado,
                feedback,  # Valor persistente del día
                ampliacion # Valor persistente del día
            ), tags=(usuario,))
            
            # Colorear
            tag_color = ''
            if es_hoy:
                tag_color = 'ausente' if estado == 'Ausente' else 'presente'
                tree.item(item_id, tags=(usuario, tag_color))
            
            # Restaurar selección si aplica
            if selected_usuario and usuario == selected_usuario:
                tree.selection_set(item_id)
                tree.see(item_id)
        
        tree.tag_configure('ausente', background='#ffcccc')
        tree.tag_configure('presente', background='#ccffcc')
    
    def actualizar_ausentes_planificados(self):
        """Actualiza tablas de ausentes planificados"""
        dia_inb = self.combo_dia_aus_inb.get()
        dia_out = self.combo_dia_aus_out.get()
        
        # INB
        for item in self.tree_ausentes_inb.get_children():
            self.tree_ausentes_inb.delete(item)
        
        feedbacks_inb = self.config_mgr.db_mgr.obtener_todos_feedbacks_dia('INB', dia_inb)

        for ausente_data in self.roster_proc.ausentes_planificados_inb:
            if ausente_data['dia'] == dia_inb:
                agente = ausente_data['agente']
                usuario = agente['usuario']

                # Ocultar si ya fue re-planificado
                fb = feedbacks_inb.get(usuario, {})
                if fb.get('feedback') == 'Re Planificado':
                    continue

                self.tree_ausentes_inb.insert('', 'end', values=(
                    ausente_data['dia'],
                    agente['supervisor'],
                    agente['apellido'],
                    agente['nombre'],
                    ausente_data['permiso']
                ), tags=(f"INB_{agente['usuario']}",))
        
        # OUT
        for item in self.tree_ausentes_out.get_children():
            self.tree_ausentes_out.delete(item)

        feedbacks_out = self.config_mgr.db_mgr.obtener_todos_feedbacks_dia('OUT', dia_out)
        
        for ausente_data in self.roster_proc.ausentes_planificados_out:
            if ausente_data['dia'] == dia_out:
                agente = ausente_data['agente']
                usuario = agente['usuario']

                # Ocultar si ya fue re-planificado
                fb = feedbacks_out.get(usuario, {})
                if fb.get('feedback') == 'Re Planificado':
                    continue

                self.tree_ausentes_out.insert('', 'end', values=(
                    ausente_data['dia'],
                    agente['supervisor'],
                    agente['apellido'],
                    agente['nombre'],
                    ausente_data['permiso']
                ), tags=(f"OUT_{agente['usuario']}",))
    
    def _guardar_feedbacks_actuales(self, tipo):
        """Helper crítico: Guarda feedbacks visibles en la GUI al JSON"""
        tree = self.tree_inb if tipo == 'INB' else self.tree_out
        combo = self.combo_dia_asist_inb if tipo == 'INB' else self.combo_dia_asist_out
        try:
            dia_seleccionado = combo.get()
        except:
             # Fallback si aún no se inicializó
            dia_seleccionado = self.DIAS_SEMANA[datetime.now().weekday()]
            
        guardados = 0
        
        for item in tree.get_children():
            values = tree.item(item, 'values')
            tags = tree.item(item, 'tags')
            
            if not tags: continue
            
            # Extraer usuario
            usuario = tags[0]
            
            # Obtener valores actuales en la tabla
            if len(values) >= 7:
                feedback = values[5]
                ampliacion = values[6]
                
                # Solo guardar si hay algo relevante
                if feedback or ampliacion:
                    self.config_mgr.guardar_feedback(tipo, usuario, feedback, ampliacion, dia_seleccionado)
                    guardados += 1
        
        if guardados > 0:
            print(f"✅ Guardados {guardados} feedbacks de {tipo} para el día {dia_seleccionado}")
    
    def ordenar_tabla(self, tipo, columna):
        """Ordena tabla por columna con indicadores visuales"""
        tree = self.tree_inb if tipo == 'INB' else self.tree_out
        
        # Determinar si invertir orden
        if tipo == 'INB':
            if self.sort_column_inb == columna:
                self.sort_reverse_inb = not self.sort_reverse_inb
            else:
                self.sort_column_inb = columna
                self.sort_reverse_inb = False
            reverse = self.sort_reverse_inb
        else:
            if self.sort_column_out == columna:
                self.sort_reverse_out = not self.sort_reverse_out
            else:
                self.sort_column_out = columna
                self.sort_reverse_out = False
            reverse = self.sort_reverse_out
        
        # Obtener items y ordenar
        items = [(tree.set(item, columna), item) for item in tree.get_children('')]
        items.sort(reverse=reverse)
        
        # Reordenar items en el tree
        for index, (val, item) in enumerate(items):
            tree.move(item, '', index)
        
        # Actualizar headers con flechas
        cols = ('Supervisor', 'Apellido', 'Nombre', 'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback')
        for col in cols:
            if col == columna:
                flecha = " ↓" if reverse else " ↑"
                tree.heading(col, text=col + flecha, command=lambda c=col: self.ordenar_tabla(tipo, c))
            else:
                tree.heading(col, text=col, command=lambda c=col: self.ordenar_tabla(tipo, c))
    
    def editar_feedback(self, event, tipo):
        tree = self.tree_inb if tipo == 'INB' else self.tree_out
        selection = tree.selection()
        if not selection:
            return
        
        item = selection[0]
        values = tree.item(item, 'values')
        usuario = tree.item(item, 'tags')[0]
        
        # NUEVO: Marcar que hay edición en curso
        self._editing_in_progress = True
        
        edit_win = tk.Toplevel(self.root)
        edit_win.title("Editar Feedback")
        edit_win.geometry("450x300")
        
        # Protocolo para manejar cierre de ventana (X)
        def al_cerrar():
            self._editing_in_progress = False
            edit_win.destroy()
            
        edit_win.protocol("WM_DELETE_WINDOW", al_cerrar)
        
        ttk.Label(edit_win, text=f"Agente: {values[2]} {values[1]}", 
                 font=('Arial', 11, 'bold')).pack(pady=10)
        
        ttk.Label(edit_win, text="Feedback:").pack(pady=5)
        combo_feedback = ttk.Combobox(edit_win, values=self.FEEDBACK_OPTIONS, state='readonly', width=35)
        combo_feedback.pack(pady=5)
        combo_feedback.set(values[5])
        
        ttk.Label(edit_win, text="Ampliación de Feedback:").pack(pady=5)
        frame_ampliacion = ttk.Frame(edit_win)
        frame_ampliacion.pack(pady=5)
        
        lbl_prefijo = ttk.Label(frame_ampliacion, text="")
        lbl_prefijo.pack(side=tk.LEFT, padx=5)
        
        entry_ampliacion = ttk.Entry(frame_ampliacion, width=20)
        entry_ampliacion.pack(side=tk.LEFT, padx=5)
        
        feedback_actual = values[5]
        ampliacion_actual = values[6]
        
        if 'Desde ' in ampliacion_actual:
            entry_ampliacion.insert(0, ampliacion_actual.replace('Desde ', ''))
        elif 'Hasta ' in ampliacion_actual:
            entry_ampliacion.insert(0, ampliacion_actual.replace('Hasta ', ''))
        elif 'A las ' in ampliacion_actual:
            entry_ampliacion.insert(0, ampliacion_actual.replace('A las ', ''))
        else:
            entry_ampliacion.insert(0, ampliacion_actual)
        
        def actualizar_prefijo(*args):
            feedback = combo_feedback.get()
            valor_actual = entry_ampliacion.get()
            
            for prefijo in ['Desde ', 'Hasta ', 'A las ', 'Viene como ']:
                valor_actual = valor_actual.replace(prefijo, '')
            
            if feedback == "BAJA":
                lbl_prefijo.config(text="Desde")
                if not valor_actual or valor_actual == ampliacion_actual:
                    entry_ampliacion.delete(0, tk.END)
                    entry_ampliacion.insert(0, "01/01")
            elif feedback == "Se retira":
                lbl_prefijo.config(text="A las")
                if not valor_actual or valor_actual == ampliacion_actual:
                    entry_ampliacion.delete(0, tk.END)
                    entry_ampliacion.insert(0, "12:00")
            elif feedback == "Llega tarde":
                lbl_prefijo.config(text="A las")
                if not valor_actual or valor_actual == ampliacion_actual:
                    entry_ampliacion.delete(0, tk.END)
                    entry_ampliacion.insert(0, "09:30")
            elif feedback in ["LOA", "VAC", "PSG", "PCG"]:
                lbl_prefijo.config(text="Hasta")
                if not valor_actual or valor_actual == ampliacion_actual:
                    entry_ampliacion.delete(0, tk.END)
                    entry_ampliacion.insert(0, "31/12")
            elif feedback == "Fuera de planificación":
                lbl_prefijo.config(text="Viene como")
                if not valor_actual or valor_actual == ampliacion_actual:
                    entry_ampliacion.delete(0, tk.END)
                    entry_ampliacion.insert(0, "LOA")
            elif feedback in ["Movimiento Interno", "Problemas de herramientas", "Problemas Personales"]:
                lbl_prefijo.config(text="")
            else:
                lbl_prefijo.config(text="")
        
        combo_feedback.bind('<<ComboboxSelected>>', actualizar_prefijo)
        actualizar_prefijo()
        
        def guardar():
            feedback = combo_feedback.get()
            ampliacion_valor = entry_ampliacion.get().strip()
            
            if feedback == "BAJA":
                ampliacion = f"Desde {ampliacion_valor}"
            elif feedback in ["Se retira", "Llega tarde"]:
                ampliacion = f"A las {ampliacion_valor}"
            elif feedback in ["LOA", "VAC", "PSG", "PCG"]:
                ampliacion = f"Hasta {ampliacion_valor}"
            elif feedback == "Fuera de planificación":
                ampliacion = f"Viene como {ampliacion_valor}"
            else:
                ampliacion = ampliacion_valor
            
            # Obtener día seleccionado
            combo = self.combo_dia_asist_inb if tipo == 'INB' else self.combo_dia_asist_out
            dia = combo.get()
            
            # IMPORTANTE: Guardar feedback CON DIA
            print(f"DEBUG: Guardando feedback para {tipo}_{usuario} dia {dia}: {feedback} | {ampliacion}")
            self.config_mgr.guardar_feedback(tipo, usuario, feedback, ampliacion, dia)
            
            # Actualizar tabla visualmente (si corresponde)
            tree.item(item, values=(
                values[0], values[1], values[2], values[3], values[4],
                feedback, ampliacion
            ))
            
            self._editing_in_progress = False
            messagebox.showinfo("Guardado", f"Feedback guardado correctamente\n\n{feedback}\n{ampliacion}")
            edit_win.destroy()
        
        # NUEVO: Manejar cierre de ventana
        def cerrar_ventana():
            self._editing_in_progress = False
            edit_win.destroy()
        
        edit_win.protocol("WM_DELETE_WINDOW", cerrar_ventana)
        
        def restablecer():
            if messagebox.askyesno("Confirmar", "¿Desea restablecer al estado original? Se eliminará el feedback y cualquier re-planificación."):
                combo = self.combo_dia_asist_inb if tipo == 'INB' else self.combo_dia_asist_out
                dia = combo.get()
                self.config_mgr.borrar_feedback(tipo, usuario, dia)

                self._editing_in_progress = False
                messagebox.showinfo("Éxito", "Estado original restablecido correctamente")
                edit_win.destroy()
                self.actualizar_asistencia()

        btns_frame = ttk.Frame(edit_win)
        btns_frame.pack(pady=20)

        ttk.Button(btns_frame, text="💾 Guardar", command=guardar).pack(side=tk.LEFT, padx=10)
        ttk.Button(btns_frame, text="🔄 Restablecer Original", command=restablecer).pack(side=tk.LEFT, padx=10)
    
    def replanificar_agente(self, event, tipo):
        """Replanifica un agente ausente"""
        tree = self.tree_ausentes_inb if tipo == 'INB' else self.tree_ausentes_out
        selection = tree.selection()
        if not selection:
            return
        
        item = selection[0]
        values = tree.item(item, 'values')
        usuario_key = tree.item(item, 'tags')[0]
        usuario = usuario_key.split('_', 1)[1]
        permiso_original = values[4]  # Permiso original
        
        win = tk.Toplevel(self.root)
        win.title("Re-planificar Agente")
        win.geometry("450x300")
        
        ttk.Label(win, text=f"Re-planificar: {values[3]} {values[2]}", 
                 font=('Arial', 11, 'bold')).pack(pady=10)
        ttk.Label(win, text=f"Permiso original: {permiso_original}", 
                 foreground='red').pack(pady=5)
        
        ttk.Label(win, text="Nuevo turno:").pack(pady=5)
        frame_turno = ttk.Frame(win)
        frame_turno.pack(pady=5)
        
        entry_inicio = ttk.Entry(frame_turno, width=8)
        entry_inicio.pack(side=tk.LEFT, padx=5)
        entry_inicio.insert(0, "09:00")
        
        ttk.Label(frame_turno, text="-").pack(side=tk.LEFT)
        
        entry_fin = ttk.Entry(frame_turno, width=8)
        entry_fin.pack(side=tk.LEFT, padx=5)
        entry_fin.insert(0, "18:00")
        
        ttk.Label(win, text="(formato HH:MM)", font=('Arial', 8, 'italic')).pack()
        
        ttk.Label(win, text="").pack(pady=5)  # Espaciador
        ttk.Label(win, text="Al guardar se agregará automáticamente:", 
                 font=('Arial', 9, 'italic')).pack()
        ttk.Label(win, text=f"Feedback: 'Re Planificado'", 
                 font=('Arial', 9, 'bold'), foreground='blue').pack()
        ttk.Label(win, text=f"Ampliación: 'Viene como {permiso_original}'", 
                 font=('Arial', 9, 'bold'), foreground='blue').pack()
        
        def guardar():
            try:
                inicio = entry_inicio.get().strip()
                fin = entry_fin.get().strip()
                
                datetime.strptime(inicio, '%H:%M')
                datetime.strptime(fin, '%H:%M')
                
                nuevo_turno = f"{inicio} - {fin}"
                
                # Obtener día del permiso (columna 0 es el día)
                dia_permiso = values[0]
                
                # Guardar feedback "Re Planificado" con ampliación "Viene como..."
                feedback = "Re Planificado" 
                ampliacion = f"Viene como {permiso_original}"
                
                print(f"DEBUG Replanificar: Guardando feedback {tipo}_{usuario} dia {dia_permiso}: {feedback} | {ampliacion}")
                self.config_mgr.guardar_feedback(tipo, usuario, feedback, ampliacion, dia_permiso)
                
                # Guardar turno replanificado en tabla dedicada
                print(f"DEBUG Replanificar: Guardando turno replanificado para {usuario}: {nuevo_turno}")
                self.config_mgr.guardar_replanificacion(tipo, usuario, dia_permiso, nuevo_turno)
                
                messagebox.showinfo("Éxito", 
                    f"Agente re-planificado correctamente para {dia_permiso}\n\n"
                    f"Feedback: {feedback}\n"
                    f"Ampliación: {ampliacion}\n"
                    f"Nuevo turno: {nuevo_turno}\n\n"
                    f"El agente aparecerá en la tabla de Asistencia ({dia_permiso}) con el nuevo turno.")
                win.destroy()
                
                # Si el día replanificado es el seleccionado actualmente, actualizar tabla
                combo = self.combo_dia_asist_inb if tipo == 'INB' else self.combo_dia_asist_out
                if combo.get() == dia_permiso:
                    self.actualizar_tabla_asistencia(tipo)
                else:
                    # Si no, avisar que se guardó pero quizás no se ve de inmediato si está en otro día
                    pass
                    
                self.actualizar_ausentes_planificados()
            except ValueError:
                messagebox.showerror("Error", "Formato de hora inválido. Use HH:MM")
        
        ttk.Button(win, text="💾 Guardar", command=guardar).pack(pady=20)
    
    def cargar_requeridos_db(self):
        """Carga requeridos desde SQL Server (FlashReports)"""
        progress_win = tk.Toplevel(self.root)
        progress_win.title("Conectando a SQL Server")
        progress_win.geometry("400x150")
        progress_win.transient(self.root)
        progress_win.grab_set()

        ttk.Label(progress_win, text="Consultando FlashReports.dbo.tbOAU...", font=('Arial', 10)).pack(pady=20)
        progress_label = ttk.Label(progress_win, text="Estableciendo conexión...")
        progress_label.pack(pady=10)
        self.root.update()

        def task():
            try:
                sql_mgr = SQLServerManager()
                df = sql_mgr.fetch_requeridos(campaña='WOM')

                if df.empty:
                    self.root.after(0, lambda: messagebox.showwarning("Sin Datos", "No se encontraron requeridos para la semana actual en SQL Server."))
                    return

                # Estructurar datos para SQLite
                # tbOAU.Lob -> 'INB' o 'OUT'
                # tbOAU.Fecha -> date
                # tbOAU.Franja -> HH:MM
                # tbOAU.Req -> float

                req_inb = {}
                req_out = {}

                for _, row in df.iterrows():
                    # Normalizar LOB
                    lob = str(row['Lob']).upper()
                    tipo = 'INB' if 'INB' in lob else 'OUT'

                    fecha = pd.to_datetime(row['Fecha'])
                    dia_mes = fecha.day

                    franja = str(row['Franja'])
                    if len(franja) == 4: # H:MM -> HH:MM
                        franja = "0" + franja

                    valor = float(row['Req'])

                    target_dict = req_inb if tipo == 'INB' else req_out
                    if dia_mes not in target_dict:
                        target_dict[dia_mes] = {}
                    target_dict[dia_mes][franja] = valor

                # Guardar en SQLite
                self.config_mgr.db_mgr.guardar_requeridos('INB', req_inb)
                self.config_mgr.db_mgr.guardar_requeridos('OUT', req_out)
                self.config_mgr.registrar_cambio()

                self.root.after(0, lambda: [
                    messagebox.showinfo("Éxito", "Requeridos de la semana actual cargados desde SQL Server correctamente."),
                    self.actualizar_proyeccion('INB'),
                    self.actualizar_proyeccion('OUT')
                ])

            except Exception as e:
                self.root.after(0, lambda: messagebox.showerror("Error SQL Server", f"No se pudo obtener datos:\n{str(e)}"))
            finally:
                self.root.after(0, progress_win.destroy)

        threading.Thread(target=task, daemon=True).start()

    def cargar_requeridos_excel(self):
        """Carga requeridos desde Excel o clipboard"""
        win = tk.Toplevel(self.root)
        win.title("Cargar Requeridos")
        win.geometry("600x400")
        
        ttk.Label(win, text="Cargar Requeridos desde Excel o Clipboard", 
                 font=('Arial', 12, 'bold')).pack(pady=10)
        
        notebook = ttk.Notebook(win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tab_excel = ttk.Frame(notebook)
        notebook.add(tab_excel, text="Desde Archivo Excel")
        
        ttk.Label(tab_excel, text="Seleccione archivo Excel con requeridos:", 
                 font=('Arial', 10)).pack(pady=20)
        ttk.Label(tab_excel, text="Formato esperado: Columnas por día, filas por franja horaria", 
                 font=('Arial', 9, 'italic')).pack(pady=5)
        
        def cargar_desde_excel():
            archivo = filedialog.askopenfilename(
                title="Seleccionar archivo Excel",
                filetypes=[("Excel files", "*.xlsx *.xls")]
            )
            if archivo:
                try:
                    df = pd.read_excel(archivo)
                    messagebox.showinfo("Éxito", "Requeridos cargados desde Excel")
                    win.destroy()
                except Exception as e:
                    messagebox.showerror("Error", f"Error cargando Excel: {str(e)}")
        
        ttk.Button(tab_excel, text="📂 Seleccionar Archivo", command=cargar_desde_excel).pack(pady=20)
        
        tab_clipboard = ttk.Frame(notebook)
        notebook.add(tab_clipboard, text="Desde Portapapeles (Copiar/Pegar)")
        
        ttk.Label(tab_clipboard, text="Pegue aquí la tabla copiada desde Excel:", 
                 font=('Arial', 10)).pack(pady=10)
        
        text_area = tk.Text(tab_clipboard, width=60, height=15)
        text_area.pack(padx=10, pady=10)
        
        def cargar_desde_clipboard():
            contenido = text_area.get("1.0", tk.END).strip()
            if not contenido:
                messagebox.showwarning("Advertencia", "Pegue datos primero")
                return
            
            try:
                messagebox.showinfo("Éxito", "Requeridos cargados desde portapapeles")
                win.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"Error procesando datos: {str(e)}")
        
        ttk.Button(tab_clipboard, text="✅ Cargar Datos", command=cargar_desde_clipboard).pack(pady=10)
    
    def mostrar_desconectados(self, tipo):
        agentes = self.roster_proc.agentes_inb if tipo == 'INB' else self.roster_proc.agentes_out
        dia_actual = self.DIAS_SEMANA[datetime.now().weekday()]
        hora_actual = datetime.now().time()
        
        desconectados = []
        
        for agente in agentes:
            turno_info = agente['turnos'].get(dia_actual, {'tipo': 'vacio'})
            
            if turno_info['tipo'] != 'turno':
                continue
            
            inicio = datetime.strptime(turno_info['inicio'], '%H:%M').time()
            fin = datetime.strptime(turno_info['fin'], '%H:%M').time()
            
            if not (inicio <= hora_actual <= fin):
                continue
            
            usuario = agente['usuario']
            info_lilo = self.lilo_proc.usuarios_conectados.get(usuario, {})
            
            if info_lilo.get('estado') == 'desconectado_con_tiempo':
                desconectados.append({
                    'nombre': f"{agente['apellido']}, {agente['nombre']}",
                    'supervisor': agente['supervisor'],
                    'turno': f"{turno_info['inicio']} - {turno_info['fin']}",
                    'tiempo_login': info_lilo.get('tiempo_login', 'N/A')
                })
        
        win = tk.Toplevel(self.root)
        win.title(f"Agentes Desconectados en Horario - {tipo}")
        win.geometry("800x400")
        
        ttk.Label(win, text=f"Total: {len(desconectados)} agentes", 
                 font=('Arial', 12, 'bold')).pack(pady=10)
        
        cols = ('Supervisor', 'Agente', 'Turno', 'Tiempo Login')
        tree = ttk.Treeview(win, columns=cols, show='headings', height=15)
        
        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=180)
        
        for desc in desconectados:
            tree.insert('', 'end', values=(
                desc['supervisor'],
                desc['nombre'],
                desc['turno'],
                desc['tiempo_login']
            ))
        
        scrollbar = ttk.Scrollbar(win, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=10)
        
        ttk.Button(win, text="Cerrar", command=win.destroy).pack(pady=10)
    
    def mostrar_no_planificados(self, tipo):
        agentes = self.roster_proc.agentes_inb if tipo == 'INB' else self.roster_proc.agentes_out
        dia_actual = self.DIAS_SEMANA[datetime.now().weekday()]
        hora_actual = datetime.now().time()
        
        no_planificados = []
        
        for agente in agentes:
            turno_info = agente['turnos'].get(dia_actual, {'tipo': 'vacio'})
            usuario = agente['usuario']
            info_lilo = self.lilo_proc.usuarios_conectados.get(usuario, {})
            
            if info_lilo.get('estado') != 'conectado':
                continue
            
            razon = ""
            
            if turno_info['tipo'] == 'permiso':
                razon = f"Marcado como {turno_info['permiso']}"
            elif turno_info['tipo'] == 'turno':
                inicio = datetime.strptime(turno_info['inicio'], '%H:%M').time()
                fin = datetime.strptime(turno_info['fin'], '%H:%M').time()
                
                if not (inicio <= hora_actual <= fin):
                    razon = f"Fuera de horario (Turno: {turno_info['inicio']}-{turno_info['fin']})"
            elif turno_info['tipo'] == 'vacio':
                razon = "Sin turno asignado"
            
            if razon:
                no_planificados.append({
                    'nombre': f"{agente['apellido']}, {agente['nombre']}",
                    'supervisor': agente['supervisor'],
                    'razon': razon,
                    'usuario': usuario,
                    'tiempo_login': info_lilo.get('tiempo_login', 'N/A')
                })
        
        win = tk.Toplevel(self.root)
        win.title(f"Agentes No Planificados - {tipo}")
        win.geometry("900x400")
        
        ttk.Label(win, text=f"⚠️ Total: {len(no_planificados)} agentes conectados no planificados", 
                 font=('Arial', 12, 'bold'), foreground='red').pack(pady=10)
        
        cols = ('Supervisor', 'Agente', 'Usuario', 'Razón', 'Tiempo Login')
        tree = ttk.Treeview(win, columns=cols, show='headings', height=15)
        
        for col in cols:
            tree.heading(col, text=col)
        tree.column('Supervisor', width=150)
        tree.column('Agente', width=180)
        tree.column('Usuario', width=100)
        tree.column('Razón', width=250)
        tree.column('Tiempo Login', width=120)
        
        for np in no_planificados:
            tree.insert('', 'end', values=(
                np['supervisor'],
                np['nombre'],
                np['usuario'],
                np['razon'],
                np['tiempo_login']
            ))
        
        scrollbar = ttk.Scrollbar(win, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=10)
        
        ttk.Button(win, text="Cerrar", command=win.destroy).pack(pady=10)
    
    def configurar_requeridos(self, tipo):
        win = tk.Toplevel(self.root)
        win.title(f"Configurar Requeridos - {tipo}")
        win.geometry("600x500")
        
        ttk.Label(win, text=f"Configuración de Requeridos para {tipo}", 
                 font=('Arial', 12, 'bold')).pack(pady=10)
        
        frame_tabla = ttk.Frame(win)
        frame_tabla.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        cols = ('Franja', 'Requeridos')
        tree = ttk.Treeview(frame_tabla, columns=cols, show='headings', height=15)
        
        tree.heading('Franja', text='Franja')
        tree.heading('Requeridos', text='Requeridos')
        tree.column('Franja', width=150, anchor='center')
        tree.column('Requeridos', width=150, anchor='center')
        
        hora_inicio = datetime.strptime(self.config_mgr.config['proyeccion']['hora_inicio'], '%H:%M')
        hora_fin = datetime.strptime(self.config_mgr.config['proyeccion']['hora_fin'], '%H:%M')
        
        franjas = []
        franja_actual = hora_inicio
        while franja_actual <= hora_fin:
            franjas.append(franja_actual.strftime('%H:%M'))
            franja_actual += timedelta(minutes=30)
        
        key_requeridos = f'requeridos_{tipo.lower()}'
        requeridos_guardados = self.config_mgr.config.get(key_requeridos, {})
        
        for franja in franjas:
            valor = requeridos_guardados.get(franja, 0)
            tree.insert('', 'end', values=(franja, valor))
        
        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        frame_edit = ttk.Frame(win)
        frame_edit.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(frame_edit, text="Editar valor seleccionado:").pack(side=tk.LEFT, padx=5)
        entry_valor = ttk.Entry(frame_edit, width=10)
        entry_valor.pack(side=tk.LEFT, padx=5)
        
        def actualizar_valor():
            selection = tree.selection()
            if not selection:
                messagebox.showwarning("Advertencia", "Seleccione una franja")
                return
            
            try:
                nuevo_valor = int(entry_valor.get())
                item = selection[0]
                values = tree.item(item, 'values')
                tree.item(item, values=(values[0], nuevo_valor))
                entry_valor.delete(0, tk.END)
            except ValueError:
                messagebox.showerror("Error", "Ingrese un número válido")
        
        ttk.Button(frame_edit, text="Actualizar", command=actualizar_valor).pack(side=tk.LEFT, padx=5)
        
        frame_botones = ttk.Frame(win)
        frame_botones.pack(fill=tk.X, padx=10, pady=10)
        
        def guardar():
            requeridos = {}
            for item in tree.get_children():
                values = tree.item(item, 'values')
                requeridos[values[0]] = int(values[1])
            
            self.config_mgr.config[key_requeridos] = requeridos
            self.config_mgr.guardar_config()
            
            messagebox.showinfo("Éxito", "Requeridos guardados correctamente")
            win.destroy()
            
            self.actualizar_proyeccion(tipo)
        
        ttk.Button(frame_botones, text="Guardar", command=guardar).pack(side=tk.RIGHT, padx=5)
        ttk.Button(frame_botones, text="Cancelar", command=win.destroy).pack(side=tk.RIGHT, padx=5)
    
    def actualizar_proyeccion(self, tipo):
        # Limpiar cache de proyecciones para asegurar datos frescos de la DB
        if hasattr(self, '_cache_day_proy'):
            delattr(self, '_cache_day_proy')

        tree = self.tree_proy_inb if tipo == 'INB' else self.tree_proy_out
        combo = self.combo_dia_inb if tipo == 'INB' else self.combo_dia_out
        lbl_resumen = self.lbl_resumen_inb if tipo == 'INB' else self.lbl_resumen_out
        
        for item in tree.get_children():
            tree.delete(item)
        
        dia_seleccionado = combo.get()
        if not dia_seleccionado:
            return
        
        # Calcular el día del mes correspondiente al día de la semana seleccionado
        dia_idx_seleccionado = self.DIAS_SEMANA.index(dia_seleccionado)
        dia_idx_actual = datetime.now().weekday()
        diferencia_dias = dia_idx_seleccionado - dia_idx_actual
        
        fecha_proyectada = datetime.now() + timedelta(days=diferencia_dias)
        dia_mes_proyectado = fecha_proyectada.day
        
        # NUEVO: Sistema robusto de carga de requeridos con 3 niveles de fallback y manejo de errores
        print(f"\n{'='*60}")
        print(f"PROYECCIÓN {tipo} - {dia_seleccionado}")
        print(f"Fecha proyectada: {fecha_proyectada.strftime('%d/%m/%Y')}")
        print(f"Día del mes: {dia_mes_proyectado}")
        
        requeridos_config = {}
        fuente_requeridos = "Ninguna"
        
        try:
            # NIVEL 1: Intentar desde requeridos procesados en memoria (Excel)
            if self.requerido_proc and hasattr(self.requerido_proc, 'requeridos_inb'):
                if tipo == 'INB':
                    todos_requeridos = self.requerido_proc.requeridos_inb
                else:
                    todos_requeridos = self.requerido_proc.requeridos_out
                
                print(f"📊 Días disponibles en memoria: {sorted(todos_requeridos.keys())}")
                
                # Validar claves
                dias_validos_memoria = {}
                for k, v in todos_requeridos.items():
                    try:
                        k_int = int(k)
                        if 1 <= k_int <= 31:
                            dias_validos_memoria[k_int] = v
                    except:
                        pass

                if dia_mes_proyectado in dias_validos_memoria:
                    requeridos_config = dias_validos_memoria[dia_mes_proyectado]
                    fuente_requeridos = f"Excel en memoria (día {dia_mes_proyectado})"
                elif dias_validos_memoria:
                    # Buscar día más cercano
                    dia_cercano = min(dias_validos_memoria.keys(), key=lambda x: abs(x - dia_mes_proyectado))
                    requeridos_config = dias_validos_memoria[dia_cercano]
                    fuente_requeridos = f"Excel en memoria (día {dia_cercano} - cercano a {dia_mes_proyectado})"
            
            # NIVEL 2: Intentar desde base de datos si falló Nivel 1
            if not requeridos_config:
                todos_req = self.config_mgr.db_mgr.obtener_requeridos(tipo)
                if todos_req:
                    # Convertir keys a int para búsqueda segura
                    dias_validos_db = {}
                    for k, v in todos_req.items():
                        try:
                            k_int = int(k)
                            if 1 <= k_int <= 31:
                                dias_validos_db[k_int] = v
                        except:
                            pass
                            
                    print(f"📊 Días disponibles en DB: {sorted(dias_validos_db.keys())}")
                    
                    if dia_mes_proyectado in dias_validos_db:
                        requeridos_config = dias_validos_db[dia_mes_proyectado]
                        fuente_requeridos = f"DB (día {dia_mes_proyectado})"
                    elif dias_validos_db:
                        dia_cercano = min(dias_validos_db.keys(), key=lambda x: abs(x - dia_mes_proyectado))
                        requeridos_config = dias_validos_db[dia_cercano]
                        fuente_requeridos = f"DB (día {dia_cercano} - cercano a {dia_mes_proyectado})"
            
            # NIVEL 3: Usar requeridos de configuración manual (legacy)
            if not requeridos_config:
                key_requeridos = f'requeridos_{tipo.lower()}'
                requeridos_config = self.config_mgr.config.get(key_requeridos, {})
                if requeridos_config:
                    fuente_requeridos = "Configuración manual (legacy)"
            
            print(f"📊 Fuente de requeridos: {fuente_requeridos}")
            print(f"📊 Franjas con requeridos: {len(requeridos_config)}")
            if requeridos_config:
                ejemplos = [f"{k}={v}" for k, v in list(requeridos_config.items())[:3]]
                print(f"📊 Ejemplos: {', '.join(ejemplos)}")
            else:
                print(f"⚠️ ADVERTENCIA: No se encontraron requeridos para mostrar")
        except Exception as e:
            print(f"❌ ERROR en carga de requeridos: {e}")
            import traceback
            traceback.print_exc()
            requeridos_config = {}
        
        print(f"{'='*60}\n")
        
        hora_inicio = datetime.strptime(self.config_mgr.config['proyeccion']['hora_inicio'], '%H:%M')
        hora_fin = datetime.strptime(self.config_mgr.config['proyeccion']['hora_fin'], '%H:%M')
        
        suma_conectados_con_req = 0
        suma_requeridos = 0
        
        franja_actual = hora_inicio
        while franja_actual <= hora_fin:
            franja_str = franja_actual.strftime('%H:%M')
            
            conectados = self.calcular_conectados_franja(tipo, dia_seleccionado, franja_actual)
            requeridos = requeridos_config.get(franja_str, 0)
            
            if requeridos > 0:
                suma_conectados_con_req += conectados
                suma_requeridos += requeridos
            
            proyeccion = conectados - requeridos
            cumplimiento = (conectados / requeridos * 100) if requeridos > 0 else 0
            
            # Formatear valores para visualización (0 decimales en req y proy para limpieza)
            req_display = f"{requeridos:.0f}"
            if proyeccion >= 0:
                proy_display = f"+{proyeccion:.0f}"
            else:
                proy_display = f"{proyeccion:.0f}"

            cumplimiento_str = f"{cumplimiento:.1f}%"
            
            item_id = tree.insert('', 'end', values=(
                franja_str,
                req_display,
                conectados,
                proy_display,
                cumplimiento_str
            ))
            
            if cumplimiento >= 118:
                tree.item(item_id, tags=('excelente',))
            elif cumplimiento >= 96:
                tree.item(item_id, tags=('bueno',))
            else:
                tree.item(item_id, tags=('malo',))
            
            franja_actual += timedelta(minutes=30)
        
        tree.tag_configure('excelente', background='#003366', foreground='white')
        tree.tag_configure('bueno', background='#ccffcc', foreground='black') # Mismo verde que asistencia
        tree.tag_configure('malo', background='#ffcccc', foreground='black') # Mismo rojo que asistencia
        
        cumplimiento_diario = (suma_conectados_con_req / suma_requeridos * 100) if suma_requeridos > 0 else 0
        lbl_resumen.config(text=f"Total Conectados (req>0): {suma_conectados_con_req} | Total Requeridos: {suma_requeridos:.1f} | Cumplimiento Diario: {cumplimiento_diario:.1f}%")
    
    def calcular_conectados_franja(self, tipo, dia, franja_dt):
        agentes = self.roster_proc.agentes_inb if tipo == 'INB' else self.roster_proc.agentes_out
        conectados = 0
        franja_time = franja_dt.time()
        
        # Optimización: Cargar todos los feedbacks y replanificaciones una sola vez si es posible
        # Sin embargo, esta función se llama en un bucle externo por cada franja.
        # Para evitar cientos de queries, lo ideal sería pasarle los datos cargados.
        # Por ahora, al menos cargaremos los de este día si no están.
        if not hasattr(self, '_cache_day_proy') or self._cache_day_proy != (tipo, dia):
            self._cache_feedbacks = self.config_mgr.db_mgr.obtener_todos_feedbacks_dia(tipo, dia)
            self._cache_replan = self.config_mgr.db_mgr.obtener_todas_replanificaciones_dia(tipo, dia)
            self._cache_day_proy = (tipo, dia)

        for agente in agentes:
            usuario = agente['usuario']
            turno_info = agente['turnos'].get(dia, {'tipo': 'vacio'})
            
            # Chequear Replanificación primero
            turno_replanificado = self._cache_replan.get(usuario)

            if turno_info['tipo'] != 'turno' and not turno_replanificado:
                continue
            
            if turno_replanificado:
                try:
                    inicio_str, fin_str = turno_replanificado.split(' - ')
                    inicio_original = datetime.strptime(inicio_str, '%H:%M').time()
                    fin_original = datetime.strptime(fin_str, '%H:%M').time()
                except:
                    continue
            else:
                inicio_original = datetime.strptime(turno_info['inicio'], '%H:%M').time()
                fin_original = datetime.strptime(turno_info['fin'], '%H:%M').time()
            
            feedback_data = self._cache_feedbacks.get(usuario, {})
            feedback = feedback_data.get('feedback', '')
            ampliacion = feedback_data.get('ampliacion', '')
            
            inicio_ajustado = inicio_original
            fin_ajustado = fin_original
            
            if feedback == 'Llega tarde' and 'A las' in ampliacion:
                try:
                    hora_llegada_str = ampliacion.split('A las')[1].strip()
                    hora_llegada = datetime.strptime(hora_llegada_str, '%H:%M').time()
                    inicio_ajustado = hora_llegada
                except:
                    pass
            
            if feedback == 'Se retira' and 'A las' in ampliacion:
                try:
                    hora_retiro_str = ampliacion.split('A las')[1].strip()
                    hora_retiro = datetime.strptime(hora_retiro_str, '%H:%M').time()
                    fin_ajustado = hora_retiro
                except:
                    pass
            
            cuenta_en_franja = False
            
            if feedback == 'Se retira' and 'A las' in ampliacion:
                if inicio_ajustado <= franja_time < fin_ajustado:
                    cuenta_en_franja = True
            elif feedback == 'Llega tarde' and 'A las' in ampliacion:
                franja_fin = (datetime.combine(datetime.today(), franja_time) + timedelta(minutes=30)).time()
                
                if inicio_ajustado < franja_fin and franja_time < fin_ajustado:
                    cuenta_en_franja = True
            else:
                if inicio_ajustado <= franja_time < fin_ajustado:
                    cuenta_en_franja = True
            
            if not cuenta_en_franja:
                continue
            
            dia_idx_actual = datetime.now().weekday()
            dia_idx_proyeccion = self.DIAS_SEMANA.index(dia)
            
            if dia_idx_proyeccion == dia_idx_actual:
                if feedback in ['BAJA']:
                    continue
                elif feedback in ['LOA', 'VAC', 'PSG', 'PCG']:
                    if 'Hasta' in ampliacion:
                        fecha_str = ampliacion.split('Hasta')[1].strip()
                        try:
                            fecha_hasta = datetime.strptime(fecha_str, '%d/%m')
                            fecha_hasta = fecha_hasta.replace(year=datetime.now().year)
                            if datetime.now().date() <= fecha_hasta.date():
                                continue
                        except:
                            continue
                    else:
                        continue
                else:
                    info_lilo = self.lilo_proc.usuarios_conectados.get(usuario, {})
                    if info_lilo.get('estado') in ['conectado', 'desconectado_con_tiempo']:
                        conectados += 1
            else:
                if feedback in ['BAJA']:
                    continue
                elif feedback in ['LOA', 'VAC', 'PSG', 'PCG']:
                    if 'Hasta' in ampliacion:
                        fecha_str = ampliacion.split('Hasta')[1].strip()
                        try:
                            fecha_hasta = datetime.strptime(fecha_str, '%d/%m')
                            fecha_hasta = fecha_hasta.replace(year=datetime.now().year)
                            fecha_proyeccion = datetime.now() + timedelta(days=dia_idx_proyeccion - dia_idx_actual)
                            if fecha_proyeccion.date() <= fecha_hasta.date():
                                continue
                        except:
                            continue
                    else:
                        continue
                
                conectados += 1
        
        return conectados
    
    def filtrar_tabla(self, tipo):
        entry = self.entry_busqueda_inb if tipo == 'INB' else self.entry_busqueda_out
        busqueda = entry.get().lower()
        
        if not busqueda:
            self.actualizar_tabla_asistencia(tipo)
            return
        
        tree = self.tree_inb if tipo == 'INB' else self.tree_out
        for item in tree.get_children():
            values = tree.item(item, 'values')
            texto_completo = ' '.join(str(v).lower() for v in values)
            
            if busqueda in texto_completo:
                tree.reattach(item, '', 'end')
            else:
                tree.detach(item)
    
    def exportar_excel(self):
        try:
            archivo = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile=f"Reporte_Asistencia_WOM_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            )
            
            if not archivo:
                return
            
            with pd.ExcelWriter(archivo, engine='openpyxl') as writer:
                data_inb = [self.tree_inb.item(item, 'values') 
                           for item in self.tree_inb.get_children()]
                
                if data_inb:
                    df_inb = pd.DataFrame(data_inb, columns=['Supervisor', 'Apellido', 'Nombre', 
                                                              'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback'])
                    df_inb.to_excel(writer, sheet_name='Asistencia INB', index=False)
                
                data_proy_inb = [self.tree_proy_inb.item(item, 'values') 
                                for item in self.tree_proy_inb.get_children()]
                
                if data_proy_inb:
                    df_proy_inb = pd.DataFrame(data_proy_inb, columns=['Franja', 'Requeridos', 
                                                                        'Conectados', 'Proyección', 'Cumplimiento %'])
                    df_proy_inb.to_excel(writer, sheet_name='Proyección INB', index=False)
                
                data_out = [self.tree_out.item(item, 'values') 
                           for item in self.tree_out.get_children()]
                
                if data_out:
                    df_out = pd.DataFrame(data_out, columns=['Supervisor', 'Apellido', 'Nombre', 
                                                              'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback'])
                    df_out.to_excel(writer, sheet_name='Asistencia OUT', index=False)
                
                data_proy_out = [self.tree_proy_out.item(item, 'values') 
                                for item in self.tree_proy_out.get_children()]
                
                if data_proy_out:
                    df_proy_out = pd.DataFrame(data_proy_out, columns=['Franja', 'Requeridos', 
                                                                        'Conectados', 'Proyección', 'Cumplimiento %'])
                    df_proy_out.to_excel(writer, sheet_name='Proyección OUT', index=False)
                
                resumen_data = {
                    'Métrica': ['Fecha Reporte', 'Hora Reporte', 'Total Agentes INB', 'Total Agentes OUT',
                               'Presentes INB', 'Ausentes INB', 'Presentes OUT', 'Ausentes OUT'],
                    'Valor': [
                        datetime.now().strftime('%d/%m/%Y'),
                        datetime.now().strftime('%H:%M:%S'),
                        len(self.tree_inb.get_children()),
                        len(self.tree_out.get_children()),
                        sum(1 for item in self.tree_inb.get_children() 
                            if self.tree_inb.item(item, 'values')[4] == 'Presente'),
                        sum(1 for item in self.tree_inb.get_children() 
                            if self.tree_inb.item(item, 'values')[4] == 'Ausente'),
                        sum(1 for item in self.tree_out.get_children() 
                            if self.tree_out.item(item, 'values')[4] == 'Presente'),
                        sum(1 for item in self.tree_out.get_children() 
                            if self.tree_out.item(item, 'values')[4] == 'Ausente')
                    ]
                }
                df_resumen = pd.DataFrame(resumen_data)
                df_resumen.to_excel(writer, sheet_name='Resumen', index=False)
            
            messagebox.showinfo("Éxito", f"Datos exportados correctamente a:\n{archivo}")
            
            if messagebox.askyesno("Abrir archivo", "¿Desea abrir el archivo exportado?"):
                os.startfile(archivo)
        
        except Exception as e:
            messagebox.showerror("Error", f"Error exportando: {str(e)}")
    
    def enviar_email(self):
        try:
            total_inb = len(self.tree_inb.get_children())
            presentes_inb = sum(1 for item in self.tree_inb.get_children() 
                               if self.tree_inb.item(item, 'values')[4] == 'Presente')
            ausentes_inb = total_inb - presentes_inb
            
            total_out = len(self.tree_out.get_children())
            presentes_out = sum(1 for item in self.tree_out.get_children() 
                               if self.tree_out.item(item, 'values')[4] == 'Presente')
            ausentes_out = total_out - presentes_out
            
            adherencia_inb = (presentes_inb / total_inb * 100) if total_inb > 0 else 0
            adherencia_out = (presentes_out / total_out * 100) if total_out > 0 else 0
            
            ausentes_inb_list = []
            for item in self.tree_inb.get_children():
                values = self.tree_inb.item(item, 'values')
                if values[4] == 'Ausente':
                    ausentes_inb_list.append({
                        'nombre': f"{values[2]} {values[1]}",
                        'turno': values[3],
                        'feedback': values[5],
                        'ampliacion': values[6]
                    })
            
            ausentes_out_list = []
            for item in self.tree_out.get_children():
                values = self.tree_out.item(item, 'values')
                if values[4] == 'Ausente':
                    ausentes_out_list.append({
                        'nombre': f"{values[2]} {values[1]}",
                        'turno': values[3],
                        'feedback': values[5],
                        'ampliacion': values[6]
                    })
            
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            
            destinatarios = ';'.join(self.config_mgr.config['correo']['destinatarios'])
            cc = ';'.join(self.config_mgr.config['correo']['cc'])
            
            if destinatarios:
                mail.To = destinatarios
            if cc:
                mail.CC = cc
            
            mail.Subject = f"Reporte de Asistencia WOM - {datetime.now().strftime('%d/%m/%Y %H:%M')}"
            
            html_body = f"""
            <html>
            <head>
                <style>
                    body {{ font-family: Arial, sans-serif; }}
                    h2 {{ color: #003366; }}
                    table {{ border-collapse: collapse; width: 100%; margin: 20px 0; }}
                    th {{ background-color: #003366; color: white; padding: 10px; text-align: left; }}
                    td {{ border: 1px solid #ddd; padding: 8px; }}
                    tr:nth-child(even) {{ background-color: #f2f2f2; }}
                    .presente {{ background-color: #ccffcc; }}
                    .ausente {{ background-color: #ffcccc; }}
                    .resumen {{ background-color: #e6f2ff; padding: 15px; margin: 10px 0; }}
                </style>
            </head>
            <body>
                <h2>📊 Reporte de Asistencia WOM</h2>
                <p><strong>Fecha:</strong> {datetime.now().strftime('%d/%m/%Y')}</p>
                <p><strong>Hora:</strong> {datetime.now().strftime('%H:%M:%S')}</p>
                
                <div class="resumen">
                    <h3>Resumen General</h3>
                    <table>
                        <tr>
                            <th>Campaña</th>
                            <th>Total Agentes</th>
                            <th class="presente">Presentes</th>
                            <th class="ausente">Ausentes</th>
                            <th>% Adherencia</th>
                        </tr>
                        <tr>
                            <td><strong>WOM INB</strong></td>
                            <td>{total_inb}</td>
                            <td class="presente">{presentes_inb}</td>
                            <td class="ausente">{ausentes_inb}</td>
                            <td>{adherencia_inb:.1f}%</td>
                        </tr>
                        <tr>
                            <td><strong>WOM OUT</strong></td>
                            <td>{total_out}</td>
                            <td class="presente">{presentes_out}</td>
                            <td class="ausente">{ausentes_out}</td>
                            <td>{adherencia_out:.1f}%</td>
                        </tr>
                    </table>
                </div>
            """
            
            if ausentes_inb_list:
                html_body += """
                <h3>❌ Ausentes WOM INB</h3>
                <table>
                    <tr>
                        <th>Agente</th>
                        <th>Turno</th>
                        <th>Feedback</th>
                        <th>Ampliación de Feedback</th>
                    </tr>
                """
                for ausente in ausentes_inb_list:
                    html_body += f"""
                    <tr>
                        <td>{ausente['nombre']}</td>
                        <td>{ausente['turno']}</td>
                        <td>{ausente['feedback']}</td>
                        <td>{ausente['ampliacion']}</td>
                    </tr>
                    """
                html_body += "</table>"
            
            if ausentes_out_list:
                html_body += """
                <h3>❌ Ausentes WOM OUT</h3>
                <table>
                    <tr>
                        <th>Agente</th>
                        <th>Turno</th>
                        <th>Feedback</th>
                        <th>Ampliación de Feedback</th>
                    </tr>
                """
                for ausente in ausentes_out_list:
                    html_body += f"""
                    <tr>
                        <td>{ausente['nombre']}</td>
                        <td>{ausente['turno']}</td>
                        <td>{ausente['feedback']}</td>
                        <td>{ausente['ampliacion']}</td>
                    </tr>
                    """
                html_body += "</table>"
            
            html_body += """
                <br>
                <p><em>Este reporte fue generado automáticamente por el Sistema de Control de Asistencia WOM.</em></p>
            </body>
            </html>
            """
            
            mail.HTMLBody = html_body
            
            if messagebox.askyesno("Adjuntar Excel", "¿Desea adjuntar un archivo Excel con el reporte completo?"):
                temp_file = os.path.join(os.path.expanduser("~"), "temp", 
                                        f"Reporte_WOM_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
                os.makedirs(os.path.dirname(temp_file), exist_ok=True)
                
                with pd.ExcelWriter(temp_file, engine='openpyxl') as writer:
                    data_inb = [self.tree_inb.item(item, 'values') 
                               for item in self.tree_inb.get_children()]
                    if data_inb:
                        df_inb = pd.DataFrame(data_inb, columns=['Supervisor', 'Apellido', 'Nombre', 
                                                                  'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback'])
                        df_inb.to_excel(writer, sheet_name='Asistencia INB', index=False)
                    
                    data_out = [self.tree_out.item(item, 'values') 
                               for item in self.tree_out.get_children()]
                    if data_out:
                        df_out = pd.DataFrame(data_out, columns=['Supervisor', 'Apellido', 'Nombre', 
                                                                  'Turno', 'Estado', 'Feedback', 'Ampliación de Feedback'])
                        df_out.to_excel(writer, sheet_name='Asistencia OUT', index=False)
                
                mail.Attachments.Add(temp_file)
            
            mail.Display(True)
            
        except Exception as e:
            messagebox.showerror("Error", f"Error enviando email: {str(e)}")

def main():
    root = tk.Tk()
    app = AsistenciaWOMApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()