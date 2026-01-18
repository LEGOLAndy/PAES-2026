#!/usr/bin/env python3
"""
PAES SISTEMA COMPLETO - VERSIÓN PARA 7 ENSAYOS ANUALES
Procesa 7 ensayos con análisis de promedios anuales para gráficos
"""

import pdfplumber
import pandas as pd
import re
from pathlib import Path
from datetime import datetime, timedelta
import warnings
from collections import defaultdict

warnings.filterwarnings('ignore')


class PAESAnalisisCompleto:
    """Procesa 7 ensayos anuales con promedios para gráficos"""

    def __init__(self):
        self.total_preguntas = 65
        # Tabla oficial PAES M1
        self.tabla_paes = {
            0: 100, 1: 170, 2: 194, 3: 216, 4: 236, 5: 256, 6: 275, 7: 292, 8: 307, 9: 320,
            10: 334, 11: 349, 12: 365, 13: 380, 14: 393, 15: 403, 16: 412, 17: 421, 18: 432, 19: 446,
            20: 460, 21: 474, 22: 486, 23: 495, 24: 502, 25: 508, 26: 516, 27: 526, 28: 539, 29: 553,
            30: 567, 31: 579, 32: 587, 33: 595, 34: 601, 35: 609, 36: 618, 37: 631, 38: 645, 39: 660,
            40: 672, 41: 682, 42: 690, 43: 699, 44: 710, 45: 723, 46: 738, 47: 753, 48: 767, 49: 780,
            50: 793, 51: 807, 52: 824, 53: 842, 54: 861, 55: 880, 56: 900, 57: 923, 58: 948, 59: 975,
            60: 1000
        }

        # Para análisis anual
        self.ejes_totales = set()
        self.habilidades_totales = set()

    def procesar_ensayos_con_especificaciones(self, num_ensayos=7, curso=None, generar_excel=False):
        """
        Procesa N ensayos (por defecto 7 para año completo)
        """
        print("\n" + "=" * 70)
        print("🎯 SISTEMA PAES COMPLETO - 7 ENSAYOS ANUALES")
        print("=" * 70)

        # Buscar PDFs
        pdfs_path = Path("data/raw_pdfs")
        archivos_pdf = list(pdfs_path.glob("*.pdf"))

        if not archivos_pdf:
            print("❌ No hay PDFs en 'data/raw_pdfs/'")
            return None

        print(f"\n📁 PDFs disponibles ({len(archivos_pdf)}):")
        for i, pdf in enumerate(archivos_pdf, 1):
            print(f"   {i}. {pdf.name}")

        # Preguntar curso si no se proporcionó
        if not curso:
            curso = input("\n📝 Ingresa el curso (ej: 4A, 4B): ").strip()

        # Seleccionar ensayos (por defecto 7, pero puede ser menos si no hay)
        num_ensayos = min(num_ensayos, len(archivos_pdf))
        print(f"\n🔍 Selecciona {num_ensayos} ensayos para análisis anual:")

        ensayos_seleccionados = []
        for i in range(num_ensayos):
            while True:
                try:
                    num = input(f"Ensayo {i + 1} (número 1-{len(archivos_pdf)}): ").strip()
                    idx = int(num) - 1

                    if 0 <= idx < len(archivos_pdf):
                        ensayo = archivos_pdf[idx]
                        if str(ensayo) not in ensayos_seleccionados:
                            ensayos_seleccionados.append(str(ensayo))
                            break
                        else:
                            print("❌ Este ensayo ya fue seleccionado. Elige otro.")
                    else:
                        print("❌ Número fuera de rango. Intenta nuevamente.")
                except ValueError:
                    print(f"❌ Debes ingresar un número (1-{len(archivos_pdf)}).")
                except KeyboardInterrupt:
                    print("\n👋 Operación cancelada")
                    return None

        # Confirmar
        print(f"\n✅ Ensayos seleccionados para análisis anual ({len(ensayos_seleccionados)}):")
        for i, ensayo in enumerate(ensayos_seleccionados, 1):
            print(f"   {i}. {Path(ensayo).name}")

        confirmar = input("\n🔧 ¿Procesar estos ensayos? (s/n): ").strip().lower()
        if confirmar != 's':
            print("👋 Operación cancelada")
            return None

        # Procesar cada ensayo
        resultados_totales = []
        print(f"\n{'=' * 50}")
        print(f"📊 PROCESANDO {len(ensayos_seleccionados)} ENSAYOS ANUALES...")
        print("=" * 50)

        for idx, pdf_path in enumerate(ensayos_seleccionados, 1):
            print(f"\n[{idx}/{num_ensayos}] Procesando: {Path(pdf_path).name}")

            # Buscar Excel de especificaciones
            excel_path = self._buscar_excel_especificaciones(pdf_path)
            if not excel_path:
                print(f"   ⚠️  No se encontró Excel de especificaciones para este ensayo")
                continue

            print(f"   📋 Excel especificaciones: {excel_path.name}")

            # Procesar ensayo con especificaciones
            df_ensayo = self._procesar_ensayo_con_especificaciones(
                pdf_path, excel_path, curso, idx
            )

            if df_ensayo is not None:
                resultados_totales.append(df_ensayo)
                print(f"   ✅ Alumnos procesados: {len(df_ensayo)}")

                # Extraer ejes y habilidades únicos para análisis anual
                self._extraer_ejes_habilidades_unicos(df_ensayo)
            else:
                print(f"   ❌ Falló el procesamiento")

        if resultados_totales:
            # Consolidar todos los ensayos
            print(f"\n📊 CONSOLIDANDO {len(resultados_totales)} ENSAYOS ANUALES...")
            df_consolidado = pd.concat(resultados_totales, ignore_index=True)

            # Aplicar análisis anual (promedios de 7 ensayos)
            print("   🔍 Calculando promedios anuales para gráficos...")
            df_consolidado = self._aplicar_analisis_anual(df_consolidado)

            # Guardar CSV
            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            csv_path = f"data/consolidado_7ensayos_{curso}_{timestamp}.csv"
            df_consolidado.to_csv(csv_path, index=False, encoding='utf-8-sig')

            print(f"\n📊 RESUMEN DE DATOS ANUALES GENERADOS:")
            print(f"   ✅ CSV guardado: {csv_path}")
            print(f"   📊 Total registros: {len(df_consolidado)}")
            print(f"   👥 Alumnos únicos: {df_consolidado['Nombre'].nunique()}")
            print(f"   📈 Ensayos procesados: {df_consolidado['Ensayo_Num'].nunique()}")
            print(f"   🔤 Ejes analizados: {len(self.ejes_totales)}")
            print(f"   🧠 Habilidades analizadas: {len(self.habilidades_totales)}")

            # Mostrar ejemplo de datos anuales
            if len(df_consolidado) > 0:
                primer_alumno = df_consolidado[df_consolidado['Nombre'] == df_consolidado['Nombre'].iloc[0]]
                if len(primer_alumno) > 0:
                    print(f"\n🔍 EJEMPLO DE PROMEDIOS ANUALES:")
                    print(f"   • Alumno: {primer_alumno['Nombre'].iloc[0]}")

                    # Buscar promedios anuales de ejes
                    ejes_promedio = [col for col in primer_alumno.columns
                                     if 'Eje_' in col and '_Promedio_Anual' in col]
                    if ejes_promedio:
                        print(f"   • Ejes con promedio anual: {len(ejes_promedio)}")
                        for col in ejes_promedio[:3]:  # Mostrar primeros 3
                            eje_nombre = col.replace('Eje_', '').replace('_Promedio_Anual', '')
                            promedio = primer_alumno[col].iloc[0]
                            if pd.notna(promedio):
                                print(f"     - {eje_nombre}: {promedio:.1f}%")

            # Generar Excel si se solicita
            if generar_excel:
                print(f"\n📊 GENERANDO EXCEL CON ANÁLISIS Y GRÁFICOS ANUALES...")
                try:
                    from generador_excel_progreso import GeneradorExcelProgreso
                    generador = GeneradorExcelProgreso(df_consolidado)
                    excel_path = generador.generar_excel_alumnos(curso)
                    print(f"   ✅ Excel con gráficos anuales generado: {excel_path}")
                except Exception as e:
                    print(f"   ⚠️  Error al generar Excel: {e}")

            return df_consolidado
        else:
            print("❌ No se pudo procesar ningún ensayo")
            return None

    def _buscar_excel_especificaciones(self, pdf_path):
        """Busca el Excel de especificaciones con el mismo nombre base"""
        pdf_nombre = Path(pdf_path).stem

        especificaciones_path = Path("data/especificaciones")
        extensiones = ['.xlsx', '.xls', '.csv']

        for ext in extensiones:
            excel_path = especificaciones_path / f"{pdf_nombre}{ext}"
            if excel_path.exists():
                return excel_path

        return None

    def _extraer_ejes_habilidades_unicos(self, df_ensayo):
        """Extrae ejes y habilidades únicos para análisis anual"""
        for col in df_ensayo.columns:
            if col.startswith('Eje_') and '_Porcentaje' in col:
                # Extraer nombre de eje (antes de _Porcentaje)
                eje = col.split('_Porcentaje')[0].replace('Eje_', '')
                self.ejes_totales.add(eje)

            if col.startswith('Habilidad_') and '_Porcentaje' in col:
                # Extraer nombre de habilidad
                habilidad = col.split('_Porcentaje')[0].replace('Habilidad_', '')
                self.habilidades_totales.add(habilidad)

    def _procesar_ensayo_con_especificaciones(self, pdf_path, excel_path, curso, num_ensayo):
        """Procesa un ensayo individual"""
        try:
            # 1. Cargar especificaciones del Excel
            especificaciones = self._cargar_especificaciones_excel(excel_path)
            if especificaciones is None:
                return None

            fecha_ensayo = especificaciones.get('fecha', 'Fecha no disponible')
            mapa_preguntas = especificaciones['mapa_preguntas']

            print(f"   📅 Fecha del ensayo: {fecha_ensayo}")
            print(f"   📝 Preguntas con especificaciones: {len(mapa_preguntas)}")

            # 2. Procesar PDF
            datos_alumnos = []

            with pdfplumber.open(pdf_path) as pdf:
                for pagina_num, pagina in enumerate(pdf.pages, 1):
                    texto = pagina.extract_text()
                    lineas = [l.strip() for l in texto.split('\n') if l.strip()]

                    # Extraer nombre
                    nombre_alumno = self._extraer_nombre_limpio(lineas, pagina_num)

                    # Extraer respuestas
                    respuestas = self._extraer_respuestas_completas(lineas)
                    if not respuestas:
                        continue

                    # Calcular estadísticas con especificaciones
                    estadisticas = self._calcular_estadisticas_con_especificaciones(
                        respuestas, mapa_preguntas, num_ensayo
                    )

                    # Crear registro completo
                    registro = {
                        'Alumno_ID': pagina_num,
                        'Nombre': nombre_alumno,
                        'Curso': curso,
                        'Ensayo_Num': num_ensayo,
                        'Ensayo_Nombre': Path(pdf_path).stem,
                        'Fecha_Ensayo': fecha_ensayo,
                        'Fecha_Procesado': datetime.now().strftime('%Y-%m-%d'),
                        'Puntaje_P': estadisticas['puntaje_p'],
                        'Puntaje_PAES': estadisticas['puntaje_paes'],
                        'Correctas_Validas': estadisticas['correctas_validas'],
                        'Incorrectas_Validas': estadisticas['incorrectas_validas'],
                        'Preguntas_Piloto': ','.join(map(str, estadisticas['preguntas_piloto'])),
                        'Total_Preguntas': 65,
                        'Preguntas_Validas': 60,
                    }

                    # AGREGAR ESTADÍSTICAS POR EJE (para cada ensayo)
                    for eje, datos in estadisticas['por_eje'].items():
                        registro[f'Eje_{eje}_Correctas'] = datos['correctas']
                        registro[f'Eje_{eje}_Total'] = datos['total']
                        registro[f'Eje_{eje}_Porcentaje'] = datos['porcentaje']
                        # Guardar porcentaje por ensayo para cálculo posterior
                        registro[f'Eje_{eje}_Porcentaje_Ensayo{num_ensayo}'] = datos['porcentaje']

                    # AGREGAR ESTADÍSTICAS POR HABILIDAD (para cada ensayo)
                    for habilidad, datos in estadisticas['por_habilidad'].items():
                        registro[f'Habilidad_{habilidad}_Correctas'] = datos['correctas']
                        registro[f'Habilidad_{habilidad}_Total'] = datos['total']
                        registro[f'Habilidad_{habilidad}_Porcentaje'] = datos['porcentaje']
                        # Guardar porcentaje por ensayo para cálculo posterior
                        registro[f'Habilidad_{habilidad}_Porcentaje_Ensayo{num_ensayo}'] = datos['porcentaje']

                    # AGREGAR RESUMEN
                    registro.update({
                        'Fortaleza_Eje': estadisticas['resumen']['fortaleza_eje'],
                        'Debilidad_Eje': estadisticas['resumen']['debilidad_eje'],
                        'Mejor_Habilidad': estadisticas['resumen']['mejor_habilidad'],
                        'Peor_Habilidad': estadisticas['resumen']['peor_habilidad'],
                    })

                    datos_alumnos.append(registro)

            if datos_alumnos:
                return pd.DataFrame(datos_alumnos)
            else:
                return None

        except Exception as e:
            print(f"   ⚠️  Error procesando ensayo {num_ensayo}: {str(e)[:100]}")
            import traceback
            traceback.print_exc()
            return None

    def _cargar_especificaciones_excel(self, excel_path):
        """Carga las especificaciones desde Excel"""
        try:
            # Leer Excel
            df = pd.read_excel(excel_path, header=0)

            # Nombres de columnas esperados
            columnas_esperadas = {
                'num_pregunta': 'Número Pregunta',
                'eje': 'Eje Temático',
                'habilidad': 'Habilidad',
                'competencia': 'Competencia'
            }

            # Verificar y ajustar nombres de columnas
            for clave, columna in columnas_esperadas.items():
                if columna not in df.columns:
                    posibles = [c for c in df.columns if clave in c.lower() or columna.lower() in c.lower()]
                    if posibles:
                        columnas_esperadas[clave] = posibles[0]
                    else:
                        print(f"     ❌ No se encontró columna para '{clave}'")
                        return None

            # Leer fecha desde celda A75
            fecha = "Fecha no disponible"
            try:
                import openpyxl
                wb = openpyxl.load_workbook(excel_path, data_only=True)
                ws = wb.active
                fecha_celda = ws['A75'].value
                if fecha_celda:
                    if isinstance(fecha_celda, datetime):
                        fecha = fecha_celda.strftime('%d/%m/%Y')
                    else:
                        fecha = str(fecha_celda).strip()
                wb.close()
            except:
                try:
                    fecha_df = pd.read_excel(excel_path, header=None, usecols="A", nrows=1, skiprows=74)
                    if not fecha_df.empty:
                        fecha_valor = fecha_df.iloc[0, 0]
                        if pd.notna(fecha_valor):
                            fecha = str(fecha_valor).strip()
                except:
                    pass

            # Crear mapa de preguntas
            mapa_preguntas = {}

            for idx, row in df.iterrows():
                try:
                    num_preg_valor = row[columnas_esperadas['num_pregunta']]
                    if pd.isna(num_preg_valor):
                        continue

                    # Convertir a número de pregunta
                    try:
                        num_pregunta = int(float(num_preg_valor))
                    except:
                        num_pregunta_str = str(num_preg_valor).strip()
                        if num_pregunta_str.isdigit():
                            num_pregunta = int(num_pregunta_str)
                        else:
                            num_pregunta_match = re.search(r'(\d+)', num_pregunta_str)
                            if num_pregunta_match:
                                num_pregunta = int(num_pregunta_match.group(1))
                            else:
                                continue

                    # Obtener valores con manejo de NaN
                    eje = str(row[columnas_esperadas['eje']]).strip() if pd.notna(
                        row[columnas_esperadas['eje']]) else f"Eje_{num_pregunta}"

                    habilidad = str(row[columnas_esperadas['habilidad']]).strip() if pd.notna(
                        row[columnas_esperadas['habilidad']]) else f"Habilidad_{num_pregunta}"

                    competencia = str(row[columnas_esperadas['competencia']]).strip() if pd.notna(
                        row[columnas_esperadas['competencia']]) else f"Competencia_{num_pregunta}"

                    # Determinar si es piloto
                    es_piloto = self._es_pregunta_piloto_excel(row, columnas_esperadas)

                    mapa_preguntas[num_pregunta] = {
                        'eje': eje,
                        'habilidad': habilidad,
                        'competencia': competencia,
                        'es_piloto': es_piloto,
                        'fila_excel': idx + 2
                    }

                except Exception as e:
                    continue

            return {
                'fecha': fecha,
                'mapa_preguntas': mapa_preguntas,
                'ejes_unicos': df[columnas_esperadas['eje']].dropna().unique() if columnas_esperadas[
                                                                                      'eje'] in df.columns else [],
                'habilidades_unicas': df[columnas_esperadas['habilidad']].dropna().unique() if columnas_esperadas[
                                                                                                   'habilidad'] in df.columns else [],
            }

        except Exception as e:
            print(f"   ❌ Error cargando Excel {excel_path.name}: {e}")
            return None

    def _es_pregunta_piloto_excel(self, fila_excel, nombres_columnas):
        """Determina si una pregunta es piloto"""
        try:
            for clave in ['competencia', 'habilidad', 'eje']:
                if clave in nombres_columnas:
                    valor = str(fila_excel[nombres_columnas[clave]])
                    if 'PILOTO' in valor.upper():
                        return True

            if 'num_pregunta' in nombres_columnas:
                num_preg = fila_excel[nombres_columnas['num_pregunta']]
                try:
                    num = int(float(num_preg))
                    if num > 60:
                        return True
                except:
                    pass

        except:
            pass

        return False

    def _extraer_nombre_limpio(self, lineas, pagina_num):
        """Extrae y limpia nombre"""
        for linea in lineas:
            if linea.startswith('Nombre'):
                nombre_crudo = linea.replace('Nombre ', '', 1).strip()
                nombre_limpio = re.sub(r'\s*ID:\s*\d+\s*', ' ', nombre_crudo, flags=re.IGNORECASE)
                nombre_limpio = re.sub(r'\s*ID\s*\d*\s*', ' ', nombre_limpio, flags=re.IGNORECASE)
                nombre_limpio = re.sub(r'\s+', ' ', nombre_limpio).strip()
                nombre_limpio = ' '.join([p.capitalize() for p in nombre_limpio.split()])
                return nombre_limpio if nombre_limpio else f"Alumno {pagina_num}"

        return f"Alumno {pagina_num}"

    def _extraer_respuestas_completas(self, lineas):
        """Extrae las 65 respuestas del PDF"""
        respuestas = []
        inicio_tabla = -1

        for i, linea in enumerate(lineas):
            if 'N° R OC PMP PO Res' in linea:
                inicio_tabla = i + 1
                break

        if inicio_tabla == -1:
            return self._crear_respuestas_vacias()

        preguntas_procesadas = 0
        for i in range(inicio_tabla, len(lineas)):
            if preguntas_procesadas >= 65:
                break

            linea = lineas[i]
            if not linea or not re.match(r'^\d', linea):
                continue

            patron = r'(\d+)\s+([A-D#])\s+([A-D#])\s+[\d,]+\s+[\d,]+\s+(Corr\.|Inc\.|Anulada)'
            matches = re.findall(patron, linea)

            for match in matches:
                num_pregunta = int(match[0])
                if 1 <= num_pregunta <= 65:
                    respuestas.append({
                        'numero': num_pregunta,
                        'respuesta': match[1],
                        'correcta': match[2],
                        'estado': match[3],
                        'es_correcta': match[3] == 'Corr.'
                    })
                    preguntas_procesadas += 1

        if len(respuestas) < 65:
            respuestas = self._completar_preguntas_faltantes(respuestas)

        respuestas.sort(key=lambda x: x['numero'])
        return respuestas

    def _calcular_estadisticas_con_especificaciones(self, respuestas, mapa_preguntas, num_ensayo):
        """Calcula estadísticas por eje y habilidad"""
        # Inicializar contadores
        correctas_validas = 0
        incorrectas_validas = 0
        preguntas_piloto = []

        # Contadores por categoría
        por_eje = {}
        por_habilidad = {}

        # Procesar cada respuesta
        for respuesta in respuestas:
            num_preg = respuesta['numero']
            es_correcta = respuesta['es_correcta']

            # Obtener especificaciones
            if num_preg in mapa_preguntas:
                espec = mapa_preguntas[num_preg]
                es_piloto = espec['es_piloto']
                eje = espec['eje']
                habilidad = espec['habilidad']
            else:
                es_piloto = (num_preg > 60)
                eje = f"Eje_{num_preg}"
                habilidad = f"Habilidad_{(num_preg % 4) + 1}"

            # Si es piloto, registrar y continuar
            if es_piloto:
                preguntas_piloto.append(num_preg)
                continue

            # Actualizar contadores generales
            if es_correcta:
                correctas_validas += 1
            else:
                incorrectas_validas += 1

            # Actualizar contadores por eje
            if eje not in por_eje:
                por_eje[eje] = {'correctas': 0, 'total': 0}
            por_eje[eje]['total'] += 1
            if es_correcta:
                por_eje[eje]['correctas'] += 1

            # Actualizar contadores por habilidad
            if habilidad not in por_habilidad:
                por_habilidad[habilidad] = {'correctas': 0, 'total': 0}
            por_habilidad[habilidad]['total'] += 1
            if es_correcta:
                por_habilidad[habilidad]['correctas'] += 1

        # Calcular porcentajes
        for eje in por_eje:
            if por_eje[eje]['total'] > 0:
                por_eje[eje]['porcentaje'] = (por_eje[eje]['correctas'] / por_eje[eje]['total']) * 100
            else:
                por_eje[eje]['porcentaje'] = 0

        for habilidad in por_habilidad:
            if por_habilidad[habilidad]['total'] > 0:
                por_habilidad[habilidad]['porcentaje'] = (
                        por_habilidad[habilidad]['correctas'] / por_habilidad[habilidad]['total'] * 100
                )

        # Calcular puntajes
        puntaje_p = correctas_validas
        puntaje_paes = self._calcular_puntaje_paes(correctas_validas)

        # Fortalezas y debilidades
        fortaleza_eje = max(por_eje.items(), key=lambda x: x[1]['porcentaje'])[0] if por_eje else "N/A"
        debilidad_eje = min(por_eje.items(), key=lambda x: x[1]['porcentaje'])[0] if por_eje else "N/A"

        mejor_habilidad = max(por_habilidad.items(), key=lambda x: x[1]['porcentaje'])[0] if por_habilidad else "N/A"
        peor_habilidad = min(por_habilidad.items(), key=lambda x: x[1]['porcentaje'])[0] if por_habilidad else "N/A"

        return {
            'puntaje_p': puntaje_p,
            'puntaje_paes': puntaje_paes,
            'correctas_validas': correctas_validas,
            'incorrectas_validas': incorrectas_validas,
            'preguntas_piloto': preguntas_piloto,
            'por_eje': por_eje,
            'por_habilidad': por_habilidad,
            'resumen': {
                'fortaleza_eje': fortaleza_eje,
                'debilidad_eje': debilidad_eje,
                'mejor_habilidad': mejor_habilidad,
                'peor_habilidad': peor_habilidad,
            }
        }

    def _aplicar_analisis_anual(self, df_consolidado):
        """Calcula promedios anuales de ejes y habilidades (7 ensayos)"""
        print("   📈 Calculando promedios anuales (7 ensayos)...")

        # Para cada alumno
        alumnos_unicos = df_consolidado['Nombre'].unique()
        total_ensayos = df_consolidado['Ensayo_Num'].max()

        print(f"   👥 Procesando {len(alumnos_unicos)} alumnos con {total_ensayos} ensayos")

        for alumno in alumnos_unicos:
            df_alumno = df_consolidado[df_consolidado['Nombre'] == alumno].copy()

            # Obtener todos los ejes del alumno
            ejes_alumno = set()
            habilidades_alumno = set()

            for col in df_alumno.columns:
                if col.startswith('Eje_') and '_Porcentaje_Ensayo' in col:
                    partes = col.split('_Porcentaje_Ensayo')[0].split('Eje_')
                    if len(partes) > 1:
                        ejes_alumno.add(partes[1])

                if col.startswith('Habilidad_') and '_Porcentaje_Ensayo' in col:
                    partes = col.split('_Porcentaje_Ensayo')[0].split('Habilidad_')
                    if len(partes) > 1:
                        habilidades_alumno.add(partes[1])

            # Para cada eje, calcular promedio anual
            for eje in ejes_alumno:
                porcentajes = []
                for ensayo_num in range(1, total_ensayos + 1):
                    col_name = f'Eje_{eje}_Porcentaje_Ensayo{ensayo_num}'
                    if col_name in df_alumno.columns:
                        valores = df_alumno[col_name].dropna()
                        if not valores.empty:
                            porcentajes.extend(valores.tolist())

                if porcentajes:
                    promedio_anual = sum(porcentajes) / len(porcentajes)
                    # Asignar a todas las filas del alumno
                    indices_alumno = df_consolidado[df_consolidado['Nombre'] == alumno].index
                    df_consolidado.loc[indices_alumno, f'Eje_{eje}_Promedio_Anual'] = round(promedio_anual, 1)

            # Para cada habilidad, calcular promedio anual
            for habilidad in habilidades_alumno:
                porcentajes = []
                for ensayo_num in range(1, total_ensayos + 1):
                    col_name = f'Habilidad_{habilidad}_Porcentaje_Ensayo{ensayo_num}'
                    if col_name in df_alumno.columns:
                        valores = df_alumno[col_name].dropna()
                        if not valores.empty:
                            porcentajes.extend(valores.tolist())

                if porcentajes:
                    promedio_anual = sum(porcentajes) / len(porcentajes)
                    # Asignar a todas las filas del alumno
                    indices_alumno = df_consolidado[df_consolidado['Nombre'] == alumno].index
                    df_consolidado.loc[indices_alumno, f'Habilidad_{habilidad}_Promedio_Anual'] = round(promedio_anual,
                                                                                                        1)

        print(f"   ✅ Promedios anuales calculados")
        return df_consolidado

    def _calcular_puntaje_paes(self, correctas_validas):
        """Calcula puntaje PAES oficial"""
        correctas_validas = max(0, min(60, int(correctas_validas)))

        if correctas_validas in self.tabla_paes:
            return self.tabla_paes[correctas_validas]

        claves = sorted(self.tabla_paes.keys())
        for i in range(len(claves) - 1):
            if claves[i] < correctas_validas < claves[i + 1]:
                proporcion = (correctas_validas - claves[i]) / (claves[i + 1] - claves[i])
                puntaje = self.tabla_paes[claves[i]] + (
                        self.tabla_paes[claves[i + 1]] - self.tabla_paes[claves[i]]) * proporcion
                return round(puntaje, 2)

        return round(100 + (correctas_validas / 60) * 900, 2)

    def _crear_respuestas_vacias(self):
        """Crea respuestas vacías"""
        return [{
            'numero': i,
            'respuesta': '',
            'correcta': '',
            'estado': 'Inc.',
            'es_correcta': False
        } for i in range(1, 66)]

    def _completar_preguntas_faltantes(self, respuestas):
        """Completa preguntas faltantes"""
        numeros_presentes = {r['numero'] for r in respuestas}
        for i in range(1, 66):
            if i not in numeros_presentes:
                respuestas.append({
                    'numero': i,
                    'respuesta': '',
                    'correcta': '',
                    'estado': 'Inc.',
                    'es_correcta': False
                })
        return respuestas


# ============================================================================
# INTERFAZ PRINCIPAL
# ============================================================================

def main():
    print("\n" + "=" * 70)
    print("🎯 SISTEMA PAES COMPLETO - 7 ENSAYOS ANUALES")
    print("=" * 70)

    # Configuración
    print("\n⚙️  CONFIGURACIÓN DEL ANÁLISIS ANUAL")
    print("-" * 40)

    # Número de ensayos a procesar (por defecto 7 para año completo)
    try:
        num_ensayos_input = input("Número de ensayos a procesar (7 para año completo, Enter=7): ").strip()
        num_ensayos = int(num_ensayos_input) if num_ensayos_input else 7
    except:
        num_ensayos = 7

    print(f"   🔢 Se procesarán {num_ensayos} ensayos")

    # Curso
    curso = input("\n📝 Curso (ej: 4A, 4B): ").strip()
    if not curso:
        print("❌ Debes ingresar un curso")
        return

    # ¿Generar Excel?
    generar_excel = input("\n¿Generar Excel con análisis y gráficos anuales? (s/n, Enter=sí): ").strip().lower()
    generar_excel = generar_excel in ['s', 'si', 'sí', '']

    # Procesar
    sistema = PAESAnalisisCompleto()
    resultado = sistema.procesar_ensayos_con_especificaciones(
        num_ensayos=num_ensayos,
        curso=curso,
        generar_excel=generar_excel
    )

    if resultado is not None:
        print(f"\n{'=' * 70}")
        print("✅ PROCESAMIENTO ANUAL COMPLETADO EXITOSAMENTE")
        print("=" * 70)
        print(f"\n📊 RESUMEN DE SALIDAS:")
        print(f"   • CSV consolidado: data/consolidado_7ensayos_{curso}_*.csv")
        print(f"   • Total registros: {len(resultado)}")
        print(f"   • Alumnos únicos: {resultado['Nombre'].nunique()}")
        print(f"   • Ensayos procesados: {resultado['Ensayo_Num'].nunique()}")

        # Mostrar ejemplo de promedios anuales
        if len(resultado) > 0:
            primer_alumno = resultado.iloc[0]
            print(f"\n🔍 EJEMPLO DE DATOS PARA GRÁFICOS:")
            print(f"   • Alumno: {primer_alumno['Nombre']}")

            # Contar promedios anuales generados
            ejes_promedio = [col for col in resultado.columns
                             if 'Eje_' in col and '_Promedio_Anual' in col]
            habilidades_promedio = [col for col in resultado.columns
                                    if 'Habilidad_' in col and '_Promedio_Anual' in col]

            if ejes_promedio:
                print(f"   • Ejes para gráfico: {len(ejes_promedio)}")
            if habilidades_promedio:
                print(f"   • Habilidades para gráfico: {len(habilidades_promedio)}")

    print(f"\n{'🎉' * 35}")
    print("SISTEMA LISTO PARA GRÁFICOS DE PROMEDIOS ANUALES")
    print(f"{'🎉' * 35}")


if __name__ == "__main__":
    main()