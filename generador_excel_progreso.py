#!/usr/bin/env python3
"""
GENERADOR DE EXCEL CON ANÁLISIS COMPLETO Y 4 GRÁFICOS
Incluye: 2 gráficos por alumno + 2 gráficos en resumen curso (promedios anuales 7 ensayos)
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import warnings

warnings.filterwarnings('ignore')


class GeneradorExcelProgreso:
    """Genera Excel con análisis completo y 4 gráficos de promedios anuales"""

    def __init__(self, df_consolidado):
        self.df = df_consolidado.copy()

        # Configuración inicial
        try:
            if 'Curso' in self.df.columns and len(self.df) > 0:
                self.curso = self.df['Curso'].iloc[0]
            else:
                self.curso = "Curso"
        except:
            self.curso = "Curso"

        self.fecha_gen = datetime.now().strftime('%d/%m/%Y %H:%M')

        # Extraer ejes y habilidades únicas CON PROMEDIOS ANUALES
        self.ejes_unicos = self._extraer_ejes_con_promedio_anual()
        self.habilidades_unicas = self._extraer_habilidades_con_promedio_anual()

    def _extraer_ejes_con_promedio_anual(self):
        """Extrae los ejes temáticos únicos que tienen promedio anual"""
        ejes = set()
        for col in self.df.columns:
            if col.startswith('Eje_') and '_Promedio_Anual' in col:
                eje = col.replace('Eje_', '').replace('_Promedio_Anual', '')
                ejes.add(eje)
        return sorted(list(ejes))

    def _extraer_habilidades_con_promedio_anual(self):
        """Extrae las habilidades únicas que tienen promedio anual"""
        habilidades = set()
        for col in self.df.columns:
            if col.startswith('Habilidad_') and '_Promedio_Anual' in col:
                habilidad = col.replace('Habilidad_', '').replace('_Promedio_Anual', '')
                habilidades.add(habilidad)
        return sorted(list(habilidades))

    def generar_excel_alumnos(self, curso):
        """Genera Excel con análisis completo y 4 gráficos"""
        try:
            # Validaciones
            if self.df.empty:
                print("❌ El DataFrame está vacío")
                return None

            columnas_necesarias = ['Nombre', 'Ensayo_Num', 'Puntaje_PAES', 'Fecha_Ensayo']
            faltan = [col for col in columnas_necesarias if col not in self.df.columns]
            if faltan:
                print(f"❌ Faltan columnas: {faltan}")
                return None

            # Crear carpeta
            output_dir = Path(f"reports/excel_progreso_con_graficos")
            output_dir.mkdir(parents=True, exist_ok=True)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            output_path = output_dir / f"progreso_7ensayos_{curso}_{timestamp}.xlsx"

            print(f"   📊 Creando Excel con 4 gráficos: {output_path.name}")

            # Crear workbook
            wb = Workbook()
            if 'Sheet' in wb.sheetnames:
                del wb['Sheet']

            # 1. RESUMEN GENERAL CON 2 GRÁFICOS
            print("   📋 Creando resumen general CON 2 GRÁFICOS...")
            self._crear_pestana_resumen_con_graficos(wb, curso)

            # 2. PESTAÑAS POR ALUMNO (CON 2 GRÁFICOS CADA UNA)
            alumnos = sorted(self.df['Nombre'].unique())
            total_alumnos = len(alumnos)

            if total_alumnos == 0:
                print("❌ No hay alumnos en los datos")
                return None

            print(f"   👥 Creando {total_alumnos} pestañas individuales CON 2 GRÁFICOS...")
            for idx, alumno in enumerate(alumnos, 1):
                df_alumno = self.df[self.df['Nombre'] == alumno].copy()
                df_alumno = df_alumno.sort_values('Ensayo_Num')

                if len(df_alumno) >= 1:
                    nombre_pestana = self._limitar_nombre_pestana(alumno, idx)
                    self._crear_pestana_alumno_con_2_graficos(wb, alumno, df_alumno, nombre_pestana)

                if idx % 5 == 0 or idx == total_alumnos:
                    print(f"      ✅ {idx}/{total_alumnos} alumnos")

            # 3. ANÁLISIS POR EJES (tabla)
            if self.ejes_unicos:
                print("   📚 Creando análisis por ejes (tabla)...")
                self._crear_pestana_analisis_ejes(wb, curso)

            # 4. ANÁLISIS POR HABILIDADES (tabla)
            if self.habilidades_unicas:
                print("   🧠 Creando análisis por habilidades (tabla)...")
                self._crear_pestana_analisis_habilidades(wb, curso)

            # 5. COMPARATIVA PAES
            print("   📈 Creando comparativa PAES...")
            self._crear_pestana_comparativa(wb, alumnos, curso)

            # 6. DATOS CRUDOS
            print("   📄 Creando datos crudos...")
            self._crear_pestana_datos_crudos(wb)

            # Guardar
            wb.save(output_path)
            print(f"\n🎉 ¡EXCEL CON 4 GRÁFICOS GENERADO!")
            print(f"📁 Ubicación: {output_path}")
            print(f"\n📋 CONTENIDO MEJORADO:")
            print("   • RESUMEN CURSO (con 2 gráficos del curso)")
            print("   • Pestañas individuales (con 2 gráficos por alumno)")
            print("   • ANÁLISIS EJES (tabla detallada)")
            print("   • ANÁLISIS HABILIDADES (tabla detallada)")
            print("   • COMPARATIVA")
            print("   • DATOS CRUDOS")
            print(f"\n📈 GRÁFICOS INCLUIDOS (promedios 7 ensayos):")
            print("   1. Gráfico de EJES por alumno")
            print("   2. Gráfico de HABILIDADES por alumno")
            print("   3. Gráfico de EJES del curso (resumen)")
            print("   4. Gráfico de HABILIDADES del curso (resumen)")

            return output_path

        except Exception as e:
            print(f"❌ Error generando Excel: {e}")
            import traceback
            traceback.print_exc()
            return None

    def _limitar_nombre_pestana(self, nombre, indice=None):
        """Limita nombre para pestaña de Excel"""
        try:
            if pd.isna(nombre) or nombre is None:
                return f"Alumno_{indice}" if indice else "Alumno"

            nombre_str = str(nombre)
            nombre_limitado = nombre_str[:28]

            if not nombre_limitado or len(nombre_str.strip()) < 2:
                return f"Alumno_{indice}" if indice else "Alumno"

            caracteres_invalidos = ['[', ']', ':', '*', '?', '/', '\\']
            for char in caracteres_invalidos:
                nombre_limitado = nombre_limitado.replace(char, '_')

            return nombre_limitado
        except:
            return f"Alumno_{indice}" if indice else "Alumno"

    def _crear_pestana_resumen_con_graficos(self, wb, curso):
        """Crea pestaña RESUMEN CURSO con 2 gráficos del curso"""
        try:
            ws = wb.create_sheet("RESUMEN CURSO")

            # Título
            ws['A1'] = f"RESUMEN DE PROGRESO PAES - CURSO {curso.upper()}"
            ws['A1'].font = Font(size=14, bold=True, color="366092")
            ws['A2'] = f"Generado: {self.fecha_gen} | Promedios de 7 ensayos anuales"
            ws['A2'].font = Font(italic=True)
            ws.merge_cells('A1:K1')
            ws.merge_cells('A2:K2')

            # Estadísticas por ensayo
            ws['A4'] = "📊 ESTADÍSTICAS POR ENSAYO"
            ws['A4'].font = Font(bold=True, size=12)
            ws.merge_cells('A4:K4')

            encabezados = [
                'Ensayo', 'Nombre', 'Fecha', 'Alumnos',
                'Prom. Puntaje P', 'Prom. Puntaje PAES',
                '% Acierto Prom.', 'Mejor PAES', 'Peor PAES', 'Tendencia'
            ]

            for col, encabezado in enumerate(encabezados, 1):
                cell = ws.cell(row=6, column=col, value=encabezado)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                     top=Side(style='thin'), bottom=Side(style='thin'))

            # Datos por ensayo
            fila = 7
            datos_ensayos = []

            for ensayo_num in sorted(self.df['Ensayo_Num'].unique()):
                df_ensayo = self.df[self.df['Ensayo_Num'] == ensayo_num]

                if len(df_ensayo) > 0:
                    nombre_ensayo = df_ensayo['Ensayo_Nombre'].iloc[
                        0] if 'Ensayo_Nombre' in df_ensayo.columns else f"Ensayo {ensayo_num}"
                    fecha_ensayo = df_ensayo['Fecha_Ensayo'].iloc[0] if 'Fecha_Ensayo' in df_ensayo.columns else "N/A"

                    prom_p = df_ensayo['Puntaje_P'].mean() if 'Puntaje_P' in df_ensayo.columns else 0
                    prom_paes = df_ensayo['Puntaje_PAES'].mean() if 'Puntaje_PAES' in df_ensayo.columns else 0
                    porc_acierto = (prom_p / 60 * 100) if 60 > 0 else 0

                    mejor_paes = df_ensayo['Puntaje_PAES'].max() if 'Puntaje_PAES' in df_ensayo.columns else 0
                    peor_paes = df_ensayo['Puntaje_PAES'].min() if 'Puntaje_PAES' in self.df.columns else 0

                    tendencia = "Primer Ensayo"
                    if ensayo_num > 1:
                        df_anterior = self.df[self.df['Ensayo_Num'] == (ensayo_num - 1)]
                        if len(df_anterior) > 0 and 'Puntaje_PAES' in df_anterior.columns:
                            prom_anterior = df_anterior['Puntaje_PAES'].mean()
                            if prom_paes > prom_anterior + 5:
                                tendencia = "↗️ Mejora"
                            elif prom_paes < prom_anterior - 5:
                                tendencia = "↘️ Retroceso"
                            else:
                                tendencia = "➡️ Estable"

                    datos_ensayos.append({
                        'num': ensayo_num,
                        'nombre': nombre_ensayo,
                        'fecha': fecha_ensayo,
                        'alumnos': len(df_ensayo),
                        'prom_p': prom_p,
                        'prom_paes': prom_paes,
                        'porc': porc_acierto,
                        'mejor': mejor_paes,
                        'peor': peor_paes,
                        'tendencia': tendencia
                    })

            datos_ensayos.sort(key=lambda x: x['num'])

            for datos in datos_ensayos:
                datos_fila = [
                    f"Ensayo {datos['num']}",
                    datos['nombre'],
                    datos['fecha'],
                    datos['alumnos'],
                    round(datos['prom_p'], 1),
                    round(datos['prom_paes'], 1),
                    f"{datos['porc']:.1f}%",
                    round(datos['mejor'], 1),
                    round(datos['peor'], 1),
                    datos['tendencia']
                ]

                for col, dato in enumerate(datos_fila, 1):
                    cell = ws.cell(row=fila, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                cell_tendencia = ws.cell(row=fila, column=10)
                if "Mejora" in datos['tendencia']:
                    cell_tendencia.font = Font(color="00B050", bold=True)
                elif "Retroceso" in datos['tendencia']:
                    cell_tendencia.font = Font(color="FF0000", bold=True)

                fila += 1

            # PROMEDIO ACUMULADO DEL CURSO
            fila += 2
            ws.cell(row=fila, column=1, value="📈 PROMEDIO ACUMULADO DEL CURSO").font = Font(bold=True, size=12)
            ws.merge_cells(f'A{fila}:K{fila}')

            fila += 1
            encabezados_acum = ['Ensayo', 'Fecha', 'Prom. PAES Ensayo', 'Prom. Acumulado', 'Tendencia Acum.']
            for col, encabezado in enumerate(encabezados_acum, 1):
                cell = ws.cell(row=fila, column=col, value=encabezado)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
                cell.alignment = Alignment(horizontal="center")

            promedios_acumulados = []
            acumulado = 0

            for i, datos in enumerate(datos_ensayos, 1):
                acumulado = (acumulado * (i - 1) + datos['prom_paes']) / i if i > 1 else datos['prom_paes']
                promedios_acumulados.append(acumulado)

            fila += 1
            fila_inicio_acum = fila
            for i, (datos, prom_acum) in enumerate(zip(datos_ensayos, promedios_acumulados)):
                fila_actual = fila_inicio_acum + i
                tendencia_acum = ""
                if i > 0:
                    if prom_acum > promedios_acumulados[i - 1]:
                        tendencia_acum = "↗️"
                    elif prom_acum < promedios_acumulados[i - 1]:
                        tendencia_acum = "↘️"
                    else:
                        tendencia_acum = "➡️"

                datos_fila = [
                    f"Ensayo {datos['num']}",
                    datos['fecha'],
                    round(datos['prom_paes'], 1),
                    round(prom_acum, 1),
                    tendencia_acum
                ]

                for col, dato in enumerate(datos_fila, 1):
                    cell = ws.cell(row=fila_actual, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                cell_tendencia = ws.cell(row=fila_actual, column=5)
                if tendencia_acum == "↗️":
                    cell_tendencia.font = Font(color="00B050", bold=True)
                elif tendencia_acum == "↘️":
                    cell_tendencia.font = Font(color="FF0000", bold=True)

            # ✅ 2 GRÁFICOS DEL CURSO (PROMEDIOS ANUALES)
            fila_graficos = fila + 10  # Espacio después de las tablas

            # Gráfico 1: EJES DEL CURSO
            if self.ejes_unicos:
                self._crear_grafico_ejes_curso(ws, curso, fila_graficos)
                fila_graficos += 20  # Espacio para siguiente gráfico

            # Gráfico 2: HABILIDADES DEL CURSO
            if self.habilidades_unicas:
                self._crear_grafico_habilidades_curso(ws, curso, fila_graficos)

            # Autoajustar columnas
            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 30)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = "A7"

        except Exception as e:
            print(f"   ⚠️  Error en pestaña resumen: {e}")

    def _crear_grafico_ejes_curso(self, ws, curso, fila_inicio):
        """Crea gráfico de barras de EJES para el curso completo"""
        try:
            # Título del gráfico
            ws.cell(row=fila_inicio, column=1, value="📊 GRÁFICO: EJES TEMÁTICOS DEL CURSO")
            ws.cell(row=fila_inicio, column=1).font = Font(bold=True, size=12, color="7030A0")
            ws.merge_cells(f'A{fila_inicio}:K{fila_inicio}')

            # Subtítulo
            ws.cell(row=fila_inicio + 1, column=1, value="Promedio anual de 7 ensayos - Curso completo")
            ws.cell(row=fila_inicio + 1, column=1).font = Font(italic=True)
            ws.merge_cells(f'A{fila_inicio + 1}:K{fila_inicio + 1}')

            # Crear tabla de datos para el gráfico
            fila_tabla = fila_inicio + 3
            ws.cell(row=fila_tabla, column=1, value="Eje Temático").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=2, value="Promedio Curso (%)").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=3, value="Nivel").font = Font(bold=True)

            # Calcular promedios del curso por eje
            datos_grafico = []
            for eje in self.ejes_unicos[:10]:  # Máximo 10 ejes para claridad
                col_promedio = f'Eje_{eje}_Promedio_Anual'
                if col_promedio in self.df.columns:
                    # Calcular promedio del curso (promedio de promedios de alumnos)
                    valores = self.df[col_promedio].dropna()
                    if not valores.empty:
                        promedio_curso = valores.mean()

                        # Determinar nivel
                        if promedio_curso >= 70:
                            nivel = "ALTO"
                            color = "00B050"
                        elif promedio_curso >= 50:
                            nivel = "MEDIO"
                            color = "FFC000"
                        else:
                            nivel = "BAJO"
                            color = "FF0000"

                        datos_grafico.append({
                            'eje': eje,
                            'promedio': promedio_curso,
                            'nivel': nivel,
                            'color': color
                        })

            # Ordenar por promedio (mayor a menor)
            datos_grafico.sort(key=lambda x: x['promedio'], reverse=True)

            # Escribir datos en tabla
            fila_datos = fila_tabla + 1
            for dato in datos_grafico:
                ws.cell(row=fila_datos, column=1, value=dato['eje'])
                ws.cell(row=fila_datos, column=2, value=f"{dato['promedio']:.1f}%")
                ws.cell(row=fila_datos, column=2).font = Font(color=dato['color'], bold=True)
                ws.cell(row=fila_datos, column=3, value=dato['nivel'])
                ws.cell(row=fila_datos, column=3).alignment = Alignment(horizontal="center")
                fila_datos += 1

            # Crear gráfico de barras
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = f"EJES TEMÁTICOS - {curso.upper()}"
            chart.y_axis.title = 'Porcentaje (%)'
            chart.x_axis.title = 'Ejes Temáticos'
            chart.legend = None

            # Datos para gráfico
            if datos_grafico:
                data = Reference(ws,
                                 min_col=2, min_row=fila_tabla + 1,
                                 max_col=2, max_row=fila_tabla + len(datos_grafico))

                categories = Reference(ws,
                                       min_col=1, min_row=fila_tabla + 1,
                                       max_row=fila_tabla + len(datos_grafico))

                chart.add_data(data, titles_from_data=False)
                chart.set_categories(categories)

                # Agregar etiquetas de datos
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True

                # Posicionar gráfico a la derecha de la tabla
                ws.add_chart(chart, f"E{fila_inicio + 3}")

                # Ajustar altura de filas
                for i in range(fila_inicio, fila_inicio + 5):
                    ws.row_dimensions[i].height = 20

            return True

        except Exception as e:
            print(f"   ⚠️  Error creando gráfico de ejes del curso: {e}")
            return False

    def _crear_grafico_habilidades_curso(self, ws, curso, fila_inicio):
        """Crea gráfico de barras de HABILIDADES para el curso completo"""
        try:
            # Título del gráfico
            ws.cell(row=fila_inicio, column=1, value="🧠 GRÁFICO: HABILIDADES DEL CURSO")
            ws.cell(row=fila_inicio, column=1).font = Font(bold=True, size=12, color="C65911")
            ws.merge_cells(f'A{fila_inicio}:K{fila_inicio}')

            # Subtítulo
            ws.cell(row=fila_inicio + 1, column=1, value="Promedio anual de 7 ensayos - Curso completo")
            ws.cell(row=fila_inicio + 1, column=1).font = Font(italic=True)
            ws.merge_cells(f'A{fila_inicio + 1}:K{fila_inicio + 1}')

            # Crear tabla de datos para el gráfico
            fila_tabla = fila_inicio + 3
            ws.cell(row=fila_tabla, column=1, value="Habilidad").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=2, value="Promedio Curso (%)").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=3, value="Nivel").font = Font(bold=True)

            # Calcular promedios del curso por habilidad
            datos_grafico = []
            for habilidad in self.habilidades_unicas[:10]:  # Máximo 10 habilidades para claridad
                col_promedio = f'Habilidad_{habilidad}_Promedio_Anual'
                if col_promedio in self.df.columns:
                    # Calcular promedio del curso
                    valores = self.df[col_promedio].dropna()
                    if not valores.empty:
                        promedio_curso = valores.mean()

                        # Determinar nivel
                        if promedio_curso >= 70:
                            nivel = "ALTO"
                            color = "00B050"
                        elif promedio_curso >= 50:
                            nivel = "MEDIO"
                            color = "FFC000"
                        else:
                            nivel = "BAJO"
                            color = "FF0000"

                        datos_grafico.append({
                            'habilidad': habilidad,
                            'promedio': promedio_curso,
                            'nivel': nivel,
                            'color': color
                        })

            # Ordenar por promedio (mayor a menor)
            datos_grafico.sort(key=lambda x: x['promedio'], reverse=True)

            # Escribir datos en tabla
            fila_datos = fila_tabla + 1
            for dato in datos_grafico:
                ws.cell(row=fila_datos, column=1, value=dato['habilidad'])
                ws.cell(row=fila_datos, column=2, value=f"{dato['promedio']:.1f}%")
                ws.cell(row=fila_datos, column=2).font = Font(color=dato['color'], bold=True)
                ws.cell(row=fila_datos, column=3, value=dato['nivel'])
                ws.cell(row=fila_datos, column=3).alignment = Alignment(horizontal="center")
                fila_datos += 1

            # Crear gráfico de barras
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = f"HABILIDADES - {curso.upper()}"
            chart.y_axis.title = 'Porcentaje (%)'
            chart.x_axis.title = 'Habilidades'
            chart.legend = None

            # Datos para gráfico
            if datos_grafico:
                data = Reference(ws,
                                 min_col=2, min_row=fila_tabla + 1,
                                 max_col=2, max_row=fila_tabla + len(datos_grafico))

                categories = Reference(ws,
                                       min_col=1, min_row=fila_tabla + 1,
                                       max_row=fila_tabla + len(datos_grafico))

                chart.add_data(data, titles_from_data=False)
                chart.set_categories(categories)

                # Agregar etiquetas de datos
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True

                # Posicionar gráfico a la derecha de la tabla
                ws.add_chart(chart, f"E{fila_inicio + 20}")

                # Ajustar altura de filas
                for i in range(fila_inicio, fila_inicio + 5):
                    ws.row_dimensions[i].height = 20

            return True

        except Exception as e:
            print(f"   ⚠️  Error creando gráfico de habilidades del curso: {e}")
            return False

    def _crear_pestana_alumno_con_2_graficos(self, wb, nombre_alumno, df_alumno, nombre_pestana):
        """Crea pestaña individual CON 2 GRÁFICOS (ejes y habilidades)"""
        try:
            ws = wb.create_sheet(nombre_pestana)

            if df_alumno.empty:
                ws['A1'] = f"Datos insuficientes para {nombre_alumno}"
                return

            # TÍTULO
            ws['A1'] = f"ANÁLISIS DE PROGRESO - {str(nombre_alumno).upper()}"
            ws['A1'].font = Font(size=14, bold=True, color="366092")
            ws.merge_cells('A1:M1')

            ws['A2'] = f"Curso: {self.curso} | Generado: {self.fecha_gen} | Promedios 7 ensayos"
            ws['A2'].font = Font(italic=True)
            ws.merge_cells('A2:M2')

            # INFORMACIÓN BÁSICA
            ws['A4'] = "📋 INFORMACIÓN DEL ALUMNO"
            ws['A4'].font = Font(bold=True, size=12)
            ws.merge_cells('A4:M4')

            datos_basicos = [
                ['Nombre:', str(nombre_alumno)],
                ['Curso:', str(self.curso)],
                ['Total Ensayos:', len(df_alumno)],
                ['Promedio anual PAES:', self._calcular_promedio_paes_anual(df_alumno)]
            ]

            for i, (etiqueta, valor) in enumerate(datos_basicos, start=5):
                ws.cell(row=i, column=1, value=etiqueta).font = Font(bold=True)
                ws.cell(row=i, column=2, value=valor)
                ws.merge_cells(f'B{i}:C{i}')

            # RESULTADOS POR ENSAYO
            fila_inicio = len(datos_basicos) + 7
            ws.cell(row=fila_inicio - 1, column=1, value="📊 RESULTADOS POR ENSAYO").font = Font(bold=True, size=12)
            ws.merge_cells(f'A{fila_inicio - 1}:M{fila_inicio - 1}')

            encabezados = [
                'Ensayo', 'Nombre', 'Fecha', 'Correctas Válidas',
                'Puntaje P', 'Puntaje PAES', '% Acierto',
                'Prom. Acumulado', 'Tendencia PAES', 'Tendencia Acum.'
            ]

            for col, encabezado in enumerate(encabezados, 1):
                cell = ws.cell(row=fila_inicio, column=col, value=encabezado)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                     top=Side(style='thin'), bottom=Side(style='thin'))

            fila = fila_inicio + 1
            puntajes_paes = []
            promedio_acumulado = 0

            for idx, (_, ensayo) in enumerate(df_alumno.iterrows()):
                num_ensayo = ensayo.get('Ensayo_Num', idx + 1)
                nombre_ensayo = ensayo.get('Ensayo_Nombre', f"Ensayo {num_ensayo}")
                fecha_ensayo = ensayo.get('Fecha_Ensayo', 'N/A')
                correctas = ensayo.get('Correctas_Validas', 0)
                puntaje_p = ensayo.get('Puntaje_P', 0)
                puntaje_paes_val = ensayo.get('Puntaje_PAES', 0)

                porc_acierto = (puntaje_p / 60 * 100) if 60 > 0 else 0

                if idx == 0:
                    promedio_acumulado = puntaje_paes_val
                else:
                    promedio_acumulado = ((promedio_acumulado * idx) + puntaje_paes_val) / (idx + 1)

                if idx == 0:
                    tendencia_paes = "Primero"
                    tendencia_acum = "Primero"
                else:
                    if puntaje_paes_val > puntajes_paes[-1] + 10:
                        tendencia_paes = "↗️"
                    elif puntaje_paes_val < puntajes_paes[-1] - 10:
                        tendencia_paes = "↘️"
                    else:
                        tendencia_paes = "➡️"

                    prom_anterior = (sum(puntajes_paes) / len(puntajes_paes)) if puntajes_paes else 0
                    if promedio_acumulado > prom_anterior + 5:
                        tendencia_acum = "↗️"
                    elif promedio_acumulado < prom_anterior - 5:
                        tendencia_acum = "↘️"
                    else:
                        tendencia_acum = "➡️"

                puntajes_paes.append(puntaje_paes_val)

                datos_fila = [
                    f"Ensayo {num_ensayo}",
                    nombre_ensayo,
                    fecha_ensayo,
                    f"{correctas}/60",
                    puntaje_p,
                    round(puntaje_paes_val, 1),
                    f"{porc_acierto:.1f}%",
                    round(promedio_acumulado, 1),
                    tendencia_paes,
                    tendencia_acum
                ]

                for col, dato in enumerate(datos_fila, 1):
                    cell = ws.cell(row=fila, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                cell_paes = ws.cell(row=fila, column=6)
                if puntaje_paes_val >= 800:
                    cell_paes.font = Font(color="00B050", bold=True)
                elif puntaje_paes_val >= 600:
                    cell_paes.font = Font(color="FFC000", bold=True)
                else:
                    cell_paes.font = Font(color="FF0000", bold=True)

                cell_tend_paes = ws.cell(row=fila, column=9)
                cell_tend_acum = ws.cell(row=fila, column=10)

                if tendencia_paes == "↗️":
                    cell_tend_paes.font = Font(color="00B050", bold=True)
                elif tendencia_paes == "↘️":
                    cell_tend_paes.font = Font(color="FF0000", bold=True)

                if tendencia_acum == "↗️":
                    cell_tend_acum.font = Font(color="00B050", bold=True)
                elif tendencia_acum == "↘️":
                    cell_tend_acum.font = Font(color="FF0000", bold=True)

                fila += 1

            # ✅ 2 GRÁFICOS POR ALUMNO (PROMEDIOS ANUALES)
            fila_graficos = fila + 3

            # Obtener datos del alumno para gráficos
            datos_ejes = self._obtener_datos_ejes_grafico(df_alumno)
            datos_habilidades = self._obtener_datos_habilidades_grafico(df_alumno)

            # Gráfico 1: EJES TEMÁTICOS
            if datos_ejes:
                self._crear_grafico_ejes_alumno(ws, nombre_alumno, datos_ejes, fila_graficos)
                fila_graficos += 20  # Espacio para siguiente gráfico

            # Gráfico 2: HABILIDADES
            if datos_habilidades:
                self._crear_grafico_habilidades_alumno(ws, nombre_alumno, datos_habilidades, fila_graficos)

            # ANÁLISIS DE FORTALEZAS Y DEBILIDADES (basado en gráficos)
            if datos_ejes and datos_habilidades:
                try:
                    fila_analisis = fila_graficos + 25  # Después de los gráficos
                    ws.cell(row=fila_analisis, column=1, value="🎯 FORTALEZAS Y DEBILIDADES (Promedio anual)")
                    ws.cell(row=fila_analisis, column=1).font = Font(bold=True, size=12)
                    ws.merge_cells(f'A{fila_analisis}:M{fila_analisis}')

                    # Fortalezas en ejes (top 3)
                    ejes_ordenados = sorted(datos_ejes.items(), key=lambda x: x[1]['promedio'], reverse=True)
                    if ejes_ordenados:
                        fila_actual = fila_analisis + 1
                        ws.cell(row=fila_actual, column=1, value="✅ FORTALEZAS EN EJES:").font = Font(bold=True,
                                                                                                      color="00B050")
                        for i, (eje, datos) in enumerate(ejes_ordenados[:3], start=fila_actual):
                            ws.cell(row=i, column=2, value=f"{eje}: {datos['promedio']:.1f}%")
                        fila_actual += 4

                    # Debilidades en ejes (bottom 3)
                    if len(ejes_ordenados) >= 3:
                        ws.cell(row=fila_actual, column=1, value="❌ DEBILIDADES EN EJES:").font = Font(bold=True,
                                                                                                       color="FF0000")
                        for i, (eje, datos) in enumerate(ejes_ordenados[-3:], start=fila_actual):
                            ws.cell(row=i, column=2, value=f"{eje}: {datos['promedio']:.1f}%")
                        fila_actual += 4

                    # Fortalezas en habilidades
                    habilidades_ordenadas = sorted(datos_habilidades.items(), key=lambda x: x[1]['promedio'],
                                                   reverse=True)
                    if habilidades_ordenadas:
                        ws.cell(row=fila_actual, column=1, value="✅ FORTALEZAS EN HABILIDADES:").font = Font(bold=True,
                                                                                                             color="00B050")
                        for i, (habilidad, datos) in enumerate(habilidades_ordenadas[:3], start=fila_actual):
                            ws.cell(row=i, column=2, value=f"{habilidad}: {datos['promedio']:.1f}%")

                    # Recomendación final
                    fila_recomendacion = fila_actual + 4
                    ws.cell(row=fila_recomendacion, column=1, value="💡 RECOMENDACIÓN ANUAL:").font = Font(bold=True)
                    recomendacion = self._generar_recomendacion_anual(df_alumno, datos_ejes, datos_habilidades)
                    ws.cell(row=fila_recomendacion, column=2, value=recomendacion)
                    ws.merge_cells(f'B{fila_recomendacion}:M{fila_recomendacion}')

                except Exception as e:
                    print(f"   ⚠️  Error en análisis alumno {nombre_alumno}: {e}")

            # Autoajustar columnas
            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 25)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = f'A{fila_inicio + 1}'

        except Exception as e:
            print(f"   ⚠️  Error en pestaña alumno {nombre_alumno}: {e}")

    def _calcular_promedio_paes_anual(self, df_alumno):
        """Calcula el promedio anual de PAES del alumno"""
        if len(df_alumno) == 0:
            return "N/A"

        promedios = df_alumno['Puntaje_PAES'].dropna()
        if len(promedios) > 0:
            return f"{promedios.mean():.1f}"
        return "N/A"

    def _obtener_datos_ejes_grafico(self, df_alumno):
        """Obtiene datos de ejes para el gráfico del alumno"""
        datos_ejes = {}

        # Tomar la última fila (tiene todos los datos consolidados)
        if len(df_alumno) > 0:
            ultima_fila = df_alumno.iloc[-1]

            # Buscar columnas de promedio anual de ejes
            for col in df_alumno.columns:
                if col.startswith('Eje_') and '_Promedio_Anual' in col:
                    eje = col.replace('Eje_', '').replace('_Promedio_Anual', '')

                    promedio = ultima_fila[col]
                    if pd.notna(promedio):
                        datos_ejes[eje] = {
                            'promedio': float(promedio),
                            'color': self._determinar_color_promedio(float(promedio))
                        }

        return datos_ejes

    def _obtener_datos_habilidades_grafico(self, df_alumno):
        """Obtiene datos de habilidades para el gráfico del alumno"""
        datos_habilidades = {}

        # Tomar la última fila
        if len(df_alumno) > 0:
            ultima_fila = df_alumno.iloc[-1]

            # Buscar columnas de promedio anual de habilidades
            for col in df_alumno.columns:
                if col.startswith('Habilidad_') and '_Promedio_Anual' in col:
                    habilidad = col.replace('Habilidad_', '').replace('_Promedio_Anual', '')

                    promedio = ultima_fila[col]
                    if pd.notna(promedio):
                        datos_habilidades[habilidad] = {
                            'promedio': float(promedio),
                            'color': self._determinar_color_promedio(float(promedio))
                        }

        return datos_habilidades

    def _determinar_color_promedio(self, promedio):
        """Determina el color según el porcentaje"""
        if promedio >= 70:
            return "00B050"  # Verde
        elif promedio >= 50:
            return "FFC000"  # Amarillo/naranja
        else:
            return "FF0000"  # Rojo

    def _crear_grafico_ejes_alumno(self, ws, nombre_alumno, datos_ejes, fila_inicio):
        """Crea gráfico de barras de EJES para un alumno"""
        try:
            # Título del gráfico
            ws.cell(row=fila_inicio, column=1, value="📊 GRÁFICO: EJES TEMÁTICOS")
            ws.cell(row=fila_inicio, column=1).font = Font(bold=True, size=11, color="7030A0")
            ws.merge_cells(f'A{fila_inicio}:G{fila_inicio}')

            # Subtítulo
            ws.cell(row=fila_inicio + 1, column=1, value=f"{nombre_alumno} - Promedio anual de 7 ensayos")
            ws.cell(row=fila_inicio + 1, column=1).font = Font(italic=True)
            ws.merge_cells(f'A{fila_inicio + 1}:G{fila_inicio + 1}')

            # Crear tabla de datos para el gráfico
            fila_tabla = fila_inicio + 3
            ws.cell(row=fila_tabla, column=1, value="Eje").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=2, value="Promedio (%)").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=3, value="Nivel").font = Font(bold=True)

            # Ordenar ejes por promedio (mayor a menor)
            ejes_ordenados = sorted(datos_ejes.items(), key=lambda x: x[1]['promedio'], reverse=True)[:8]  # Top 8

            # Escribir datos en tabla
            fila_datos = fila_tabla + 1
            for eje, datos in ejes_ordenados:
                ws.cell(row=fila_datos, column=1, value=eje)
                ws.cell(row=fila_datos, column=2, value=f"{datos['promedio']:.1f}%")
                ws.cell(row=fila_datos, column=2).font = Font(color=datos['color'], bold=True)

                # Determinar nivel
                if datos['promedio'] >= 70:
                    nivel = "ALTO"
                elif datos['promedio'] >= 50:
                    nivel = "MEDIO"
                else:
                    nivel = "BAJO"

                ws.cell(row=fila_datos, column=3, value=nivel)
                ws.cell(row=fila_datos, column=3).alignment = Alignment(horizontal="center")

                fila_datos += 1

            # Crear gráfico de barras
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = f"EJES - {nombre_alumno.split()[0]}"
            chart.y_axis.title = 'Porcentaje (%)'
            chart.x_axis.title = 'Ejes Temáticos'
            chart.legend = None

            # Datos para gráfico
            if ejes_ordenados:
                data = Reference(ws,
                                 min_col=2, min_row=fila_tabla + 1,
                                 max_col=2, max_row=fila_tabla + len(ejes_ordenados))

                categories = Reference(ws,
                                       min_col=1, min_row=fila_tabla + 1,
                                       max_row=fila_tabla + len(ejes_ordenados))

                chart.add_data(data, titles_from_data=False)
                chart.set_categories(categories)

                # Agregar etiquetas de datos
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True

                # Posicionar gráfico a la derecha
                ws.add_chart(chart, f"E{fila_inicio + 3}")

            return True

        except Exception as e:
            print(f"   ⚠️  Error creando gráfico de ejes para {nombre_alumno}: {e}")
            return False

    def _crear_grafico_habilidades_alumno(self, ws, nombre_alumno, datos_habilidades, fila_inicio):
        """Crea gráfico de barras de HABILIDADES para un alumno"""
        try:
            # Título del gráfico
            ws.cell(row=fila_inicio, column=1, value="🧠 GRÁFICO: HABILIDADES")
            ws.cell(row=fila_inicio, column=1).font = Font(bold=True, size=11, color="C65911")
            ws.merge_cells(f'A{fila_inicio}:G{fila_inicio}')

            # Subtítulo
            ws.cell(row=fila_inicio + 1, column=1, value=f"{nombre_alumno} - Promedio anual de 7 ensayos")
            ws.cell(row=fila_inicio + 1, column=1).font = Font(italic=True)
            ws.merge_cells(f'A{fila_inicio + 1}:G{fila_inicio + 1}')

            # Crear tabla de datos para el gráfico
            fila_tabla = fila_inicio + 3
            ws.cell(row=fila_tabla, column=1, value="Habilidad").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=2, value="Promedio (%)").font = Font(bold=True)
            ws.cell(row=fila_tabla, column=3, value="Nivel").font = Font(bold=True)

            # Ordenar habilidades por promedio (mayor a menor)
            habilidades_ordenadas = sorted(datos_habilidades.items(), key=lambda x: x[1]['promedio'], reverse=True)[
                                    :8]  # Top 8

            # Escribir datos en tabla
            fila_datos = fila_tabla + 1
            for habilidad, datos in habilidades_ordenadas:
                ws.cell(row=fila_datos, column=1, value=habilidad)
                ws.cell(row=fila_datos, column=2, value=f"{datos['promedio']:.1f}%")
                ws.cell(row=fila_datos, column=2).font = Font(color=datos['color'], bold=True)

                # Determinar nivel
                if datos['promedio'] >= 70:
                    nivel = "ALTO"
                elif datos['promedio'] >= 50:
                    nivel = "MEDIO"
                else:
                    nivel = "BAJO"

                ws.cell(row=fila_datos, column=3, value=nivel)
                ws.cell(row=fila_datos, column=3).alignment = Alignment(horizontal="center")

                fila_datos += 1

            # Crear gráfico de barras
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = f"HABILIDADES - {nombre_alumno.split()[0]}"
            chart.y_axis.title = 'Porcentaje (%)'
            chart.x_axis.title = 'Habilidades'
            chart.legend = None

            # Datos para gráfico
            if habilidades_ordenadas:
                data = Reference(ws,
                                 min_col=2, min_row=fila_tabla + 1,
                                 max_col=2, max_row=fila_tabla + len(habilidades_ordenadas))

                categories = Reference(ws,
                                       min_col=1, min_row=fila_tabla + 1,
                                       max_row=fila_tabla + len(habilidades_ordenadas))

                chart.add_data(data, titles_from_data=False)
                chart.set_categories(categories)

                # Agregar etiquetas de datos
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True

                # Posicionar gráfico a la derecha
                ws.add_chart(chart, f"E{fila_inicio + 20}")

            return True

        except Exception as e:
            print(f"   ⚠️  Error creando gráfico de habilidades para {nombre_alumno}: {e}")
            return False

    def _generar_recomendacion_anual(self, df_alumno, datos_ejes, datos_habilidades):
        """Genera recomendación basada en promedios anuales"""
        try:
            # Calcular promedio anual de PAES
            promedio_paes = df_alumno['Puntaje_PAES'].mean() if 'Puntaje_PAES' in df_alumno.columns else 0

            # Identificar áreas débiles
            ejes_bajos = []
            for eje, datos in datos_ejes.items():
                if datos['promedio'] < 50:
                    ejes_bajos.append(f"{eje} ({datos['promedio']:.1f}%)")

            habilidades_bajas = []
            for habilidad, datos in datos_habilidades.items():
                if datos['promedio'] < 50:
                    habilidades_bajas.append(f"{habilidad} ({datos['promedio']:.1f}%)")

            # Generar recomendación según nivel
            if promedio_paes >= 800:
                return f"Excelente rendimiento anual ({promedio_paes:.1f} PAES). Mantén la consistencia en tu preparación."
            elif promedio_paes >= 600:
                if ejes_bajos or habilidades_bajas:
                    return f"Buen rendimiento anual ({promedio_paes:.1f} PAES). Enfócate en mejorar: {', '.join((ejes_bajos + habilidades_bajas)[:2])}."
                else:
                    return f"Buen rendimiento anual ({promedio_paes:.1f} PAES). Todas las áreas sobre 50%. Continúa con el buen trabajo."
            else:
                if ejes_bajos or habilidades_bajas:
                    return f"Necesita mejorar ({promedio_paes:.1f} PAES). Prioriza: {', '.join((ejes_bajos + habilidades_bajas)[:3])}. Revisa conceptos básicos."
                else:
                    return f"Necesita mejorar ({promedio_paes:.1f} PAES). Revisa estrategias de resolución y administración del tiempo."
        except:
            return "Revisar resultados con profesor para planificación del próximo año."

    # ============================================================================
    # FUNCIONES EXISTENTES (MANTENIDAS)
    # ============================================================================

    def _crear_pestana_analisis_ejes(self, wb, curso):
        """Crea pestaña con análisis por ejes temáticos (tabla)"""
        try:
            ws = wb.create_sheet("ANÁLISIS EJES")

            ws['A1'] = f"ANÁLISIS POR EJES TEMÁTICOS - {curso.upper()}"
            ws['A1'].font = Font(size=14, bold=True, color="7030A0")
            ws.merge_cells('A1:F1')

            ws['A2'] = f"Generado: {self.fecha_gen}"
            ws['A2'].font = Font(italic=True)
            ws.merge_cells('A2:F2')

            fila_inicio = 4
            encabezados = ['Eje Temático', 'Ensayo 1', 'Ensayo 2', 'Ensayo 3', 'Promedio', 'Tendencia']

            for col, encabezado in enumerate(encabezados, 1):
                cell = ws.cell(row=fila_inicio, column=col, value=encabezado)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
                cell.alignment = Alignment(horizontal="center")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                     top=Side(style='thin'), bottom=Side(style='thin'))

            fila = fila_inicio + 1

            for eje in self.ejes_unicos:
                col_porcentaje = f'Eje_{eje}_Porcentaje'

                if col_porcentaje not in self.df.columns:
                    continue

                promedios_por_ensayo = []
                for ensayo_num in sorted(self.df['Ensayo_Num'].unique()):
                    df_ensayo = self.df[self.df['Ensayo_Num'] == ensayo_num]
                    if not df_ensayo.empty:
                        promedio = df_ensayo[col_porcentaje].mean()
                        promedios_por_ensayo.append(round(promedio, 1))
                    else:
                        promedios_por_ensayo.append(0)

                promedio_general = np.mean(promedios_por_ensayo) if promedios_por_ensayo else 0

                tendencia = ""
                if len(promedios_por_ensayo) >= 2:
                    if promedios_por_ensayo[-1] > promedios_por_ensayo[0] + 5:
                        tendencia = "↗️ Mejora"
                    elif promedios_por_ensayo[-1] < promedios_por_ensayo[0] - 5:
                        tendencia = "↘️ Retroceso"
                    else:
                        tendencia = "➡️ Estable"

                datos_fila = [eje]
                datos_fila.extend(promedios_por_ensayo[:3])
                datos_fila.extend([round(promedio_general, 1), tendencia])

                for col, dato in enumerate(datos_fila, 1):
                    cell = ws.cell(row=fila, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                cell_promedio = ws.cell(row=fila, column=5)
                if promedio_general >= 70:
                    cell_promedio.font = Font(color="00B050", bold=True)
                elif promedio_general >= 50:
                    cell_promedio.font = Font(color="FFC000", bold=True)
                else:
                    cell_promedio.font = Font(color="FF0000", bold=True)

                cell_tendencia = ws.cell(row=fila, column=6)
                if "Mejora" in tendencia:
                    cell_tendencia.font = Font(color="00B050", bold=True)
                elif "Retroceso" in tendencia:
                    cell_tendencia.font = Font(color="FF0000", bold=True)

                fila += 1

            if len(self.ejes_unicos) > 0 and fila > fila_inicio + 1:
                range_cells = f"B{fila_inicio + 1}:D{fila - 1}"
                color_scale = ColorScaleRule(start_type='min', start_color='FF0000',
                                             mid_type='percentile', mid_value=50, mid_color='FFFF00',
                                             end_type='max', end_color='00B050')
                ws.conditional_formatting.add(range_cells, color_scale)

            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 20)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = "A5"

        except Exception as e:
            print(f"   ⚠️  Error en pestaña análisis ejes: {e}")

    def _crear_pestana_analisis_habilidades(self, wb, curso):
        """Crea pestaña con análisis por habilidades (tabla)"""
        try:
            ws = wb.create_sheet("ANÁLISIS HABILIDADES")

            ws['A1'] = f"ANÁLISIS POR HABILIDADES - {curso.upper()}"
            ws['A1'].font = Font(size=14, bold=True, color="C65911")
            ws.merge_cells('A1:F1')

            ws['A2'] = f"Generado: {self.fecha_gen}"
            ws['A2'].font = Font(italic=True)
            ws.merge_cells('A2:F2')

            fila_inicio = 4
            encabezados = ['Habilidad', 'Ensayo 1', 'Ensayo 2', 'Ensayo 3', 'Promedio', 'Tendencia']

            for col, encabezado in enumerate(encabezados, 1):
                cell = ws.cell(row=fila_inicio, column=col, value=encabezado)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="C65911", end_color="C65911", fill_type="solid")
                cell.alignment = Alignment(horizontal="center")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                     top=Side(style='thin'), bottom=Side(style='thin'))

            fila = fila_inicio + 1

            for habilidad in self.habilidades_unicas:
                col_porcentaje = f'Habilidad_{habilidad}_Porcentaje'

                if col_porcentaje not in self.df.columns:
                    continue

                promedios_por_ensayo = []
                for ensayo_num in sorted(self.df['Ensayo_Num'].unique()):
                    df_ensayo = self.df[self.df['Ensayo_Num'] == ensayo_num]
                    if not df_ensayo.empty:
                        promedio = df_ensayo[col_porcentaje].mean()
                        promedios_por_ensayo.append(round(promedio, 1))
                    else:
                        promedios_por_ensayo.append(0)

                promedio_general = np.mean(promedios_por_ensayo) if promedios_por_ensayo else 0

                tendencia = ""
                if len(promedios_por_ensayo) >= 2:
                    if promedios_por_ensayo[-1] > promedios_por_ensayo[0] + 5:
                        tendencia = "↗️ Mejora"
                    elif promedios_por_ensayo[-1] < promedios_por_ensayo[0] - 5:
                        tendencia = "↘️ Retroceso"
                    else:
                        tendencia = "➡️ Estable"

                datos_fila = [habilidad]
                datos_fila.extend(promedios_por_ensayo[:3])
                datos_fila.extend([round(promedio_general, 1), tendencia])

                for col, dato in enumerate(datos_fila, 1):
                    cell = ws.cell(row=fila, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                cell_promedio = ws.cell(row=fila, column=5)
                if promedio_general >= 70:
                    cell_promedio.font = Font(color="00B050", bold=True)
                elif promedio_general >= 50:
                    cell_promedio.font = Font(color="FFC000", bold=True)
                else:
                    cell_promedio.font = Font(color="FF0000", bold=True)

                fila += 1

            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 20)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = "A5"

        except Exception as e:
            print(f"   ⚠️  Error en pestaña análisis habilidades: {e}")

    def _crear_pestana_comparativa(self, wb, alumnos, curso):
        """Crea pestaña con comparativa de alumnos"""
        try:
            ws = wb.create_sheet("COMPARATIVA")

            ws['A1'] = f"COMPARATIVA DE ALUMNOS - {curso.upper()}"
            ws['A1'].font = Font(size=14, bold=True, color="366092")
            ws.merge_cells('A1:J1')

            ws['A2'] = f"Generado: {self.fecha_gen}"
            ws['A2'].font = Font(italic=True)
            ws.merge_cells('A2:J2')

            encabezados = ['Alumno', 'Ensayo 1', 'Ensayo 2', 'Ensayo 3',
                           'Promedio PAES', 'Mejora', '% Mejora',
                           'Tendencia', 'Ranking', 'Nivel']

            for col, encabezado in enumerate(encabezados, 1):
                cell = ws.cell(row=4, column=col, value=encabezado)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.alignment = Alignment(horizontal="center")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                     top=Side(style='thin'), bottom=Side(style='thin'))

            fila = 5
            datos_alumnos = []

            for alumno in alumnos:
                df_alumno = self.df[self.df['Nombre'] == alumno].copy()
                df_alumno = df_alumno.sort_values('Ensayo_Num')

                if len(df_alumno) >= 1:
                    puntajes = {}
                    for _, ensayo in df_alumno.iterrows():
                        num = ensayo.get('Ensayo_Num', 0)
                        puntaje = ensayo.get('Puntaje_PAES', 0)
                        if num in [1, 2, 3]:
                            puntajes[f"Ensayo {num}"] = round(float(puntaje), 1)

                    ensayo_1 = puntajes.get('Ensayo 1', 0)
                    ensayo_2 = puntajes.get('Ensayo 2', 0)
                    ensayo_3 = puntajes.get('Ensayo 3', 0)

                    puntajes_lista = [p for p in [ensayo_1, ensayo_2, ensayo_3] if p > 0]
                    promedio = np.mean(puntajes_lista) if puntajes_lista else 0

                    if promedio >= 800:
                        nivel = "EXCELENTE"
                    elif promedio >= 700:
                        nivel = "MUY BUENO"
                    elif promedio >= 600:
                        nivel = "BUENO"
                    elif promedio >= 500:
                        nivel = "REGULAR"
                    else:
                        nivel = "POR MEJORAR"

                    mejora = 0
                    porc_mejora = 0
                    tendencia = "N/A"

                    if ensayo_1 > 0 and ensayo_3 > 0:
                        mejora = ensayo_3 - ensayo_1
                        porc_mejora = (mejora / 1000 * 100)

                        if mejora > 50:
                            tendencia = "↗️ FUERTE MEJORA"
                        elif mejora > 20:
                            tendencia = "↗️ MEJORA"
                        elif mejora > 0:
                            tendencia = "↗️ LEVE MEJORA"
                        elif mejora == 0:
                            tendencia = "➡️ ESTABLE"
                        else:
                            tendencia = "↘️ RETROCESO"

                    datos_alumnos.append({
                        'alumno': alumno,
                        'ensayo_1': ensayo_1,
                        'ensayo_2': ensayo_2,
                        'ensayo_3': ensayo_3,
                        'promedio': promedio,
                        'mejora': mejora,
                        'porc_mejora': porc_mejora,
                        'tendencia': tendencia,
                        'nivel': nivel
                    })

            datos_alumnos.sort(key=lambda x: x['promedio'], reverse=True)

            for idx, datos in enumerate(datos_alumnos, start=1):
                fila_datos = [
                    datos['alumno'],
                    datos['ensayo_1'] if datos['ensayo_1'] > 0 else "N/A",
                    datos['ensayo_2'] if datos['ensayo_2'] > 0 else "N/A",
                    datos['ensayo_3'] if datos['ensayo_3'] > 0 else "N/A",
                    round(datos['promedio'], 1) if datos['promedio'] > 0 else "N/A",
                    f"{datos['mejora']:+.1f}" if datos['mejora'] != 0 else "N/A",
                    f"{datos['porc_mejora']:+.1f}%" if datos['porc_mejora'] != 0 else "N/A",
                    datos['tendencia'],
                    f"{idx}°",
                    datos['nivel']
                ]

                for col, dato in enumerate(fila_datos, 1):
                    cell = ws.cell(row=fila, column=col, value=dato)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                         top=Side(style='thin'), bottom=Side(style='thin'))

                    if col == 6 and isinstance(dato, str):
                        if '+' in dato:
                            cell.font = Font(color="00B050", bold=True)
                        elif '-' in dato:
                            cell.font = Font(color="FF0000", bold=True)

                    if col == 10:
                        if datos['nivel'] == "EXCELENTE":
                            cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                            cell.font = Font(color="006100", bold=True)
                        elif datos['nivel'] == "MUY BUENO":
                            cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
                            cell.font = Font(color="548235", bold=True)
                        elif datos['nivel'] == "BUENO":
                            cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                            cell.font = Font(color="9C6500", bold=True)
                        elif datos['nivel'] == "REGULAR":
                            cell.fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
                            cell.font = Font(color="C65911", bold=True)

                fila += 1

            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 25)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = "A5"

        except Exception as e:
            print(f"   ⚠️  Error en pestaña comparativa: {e}")

    def _crear_pestana_datos_crudos(self, wb):
        """Crea pestaña con todos los datos"""
        try:
            ws = wb.create_sheet("DATOS CRUDOS")

            if not self.df.empty:
                for c_idx, col_name in enumerate(self.df.columns, start=1):
                    ws.cell(row=1, column=c_idx, value=col_name)
                    ws.cell(row=1, column=c_idx).font = Font(bold=True)
                    ws.cell(row=1, column=c_idx).fill = PatternFill(
                        start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
                    )

            for r_idx, (_, row) in enumerate(self.df.iterrows(), start=2):
                for c_idx, col_name in enumerate(self.df.columns, start=1):
                    value = row[col_name]
                    ws.cell(row=r_idx, column=c_idx, value=value)

            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 30)
                ws.column_dimensions[column_letter].width = adjusted_width

            ws.freeze_panes = "A2"

        except Exception as e:
            print(f"   ⚠️  Error en pestaña datos crudos: {e}")


# ============================================================================
# INTERFAZ INDEPENDIENTE
# ============================================================================

def main_standalone():
    """Ejecuta el generador de forma independiente"""
    print("\n" + "=" * 60)
    print("📊 GENERADOR DE EXCEL CON 4 GRÁFICOS (7 ENSAYOS ANUALES)")
    print("=" * 60)

    try:
        # Buscar CSVs consolidados de 7 ensayos
        csv_dir = Path("data")
        archivos_csv = list(csv_dir.glob("consolidado_7ensayos_*.csv"))

        if not archivos_csv:
            # Buscar cualquier consolidado
            archivos_csv = list(csv_dir.glob("consolidado_*.csv"))
            print("⚠️  No se encontraron archivos de 7 ensayos específicos")
            print("   Buscando cualquier archivo consolidado...")

        if not archivos_csv:
            print("❌ No hay archivos CSV consolidados")
            print("   Ejecuta primero 'paes_sistema_completo.py' (configura 7 ensayos)")
            return

        print(f"\n📁 Archivos CSV disponibles ({len(archivos_csv)}):")
        for i, csv in enumerate(archivos_csv, 1):
            print(f"   {i}. {csv.name}")

        try:
            seleccion = input(f"\n🔍 Selecciona archivo (1-{len(archivos_csv)}): ").strip()
            idx = int(seleccion) - 1

            if 0 <= idx < len(archivos_csv):
                csv_path = archivos_csv[idx]
                # Extraer curso del nombre
                if '7ensayos_' in csv_path.name:
                    curso = csv_path.name.split('7ensayos_')[1].split('_')[0]
                else:
                    curso = csv_path.stem.replace('consolidado_', '').split('_')[0]

                print(f"\n📥 Cargando: {csv_path.name}")
                df = pd.read_csv(csv_path, encoding='utf-8-sig')
                print(f"   ✅ Registros: {len(df)}")
                print(f"   👥 Alumnos: {df['Nombre'].nunique() if 'Nombre' in df.columns else 0}")
                print(f"   📊 Ensayos: {df['Ensayo_Num'].nunique() if 'Ensayo_Num' in df.columns else 0}")

                if df.empty:
                    print("❌ CSV vacío")
                    return

                # Verificar que tiene datos para gráficos
                tiene_promedios_anuales = any('Promedio_Anual' in col for col in df.columns)
                if not tiene_promedios_anuales:
                    print("⚠️  El CSV no tiene promedios anuales. Asegúrate de procesar 7 ensayos.")
                    print("   Ejecuta 'paes_sistema_completo.py' con 7 ensayos para mejores gráficos.")

                # Generar Excel con 4 gráficos
                generador = GeneradorExcelProgreso(df)
                excel_path = generador.generar_excel_alumnos(curso)

                if excel_path:
                    print(f"\n🎉 ¡EXCEL CON 4 GRÁFICOS GENERADO!")
                    print(f"📁 Ubicación: {excel_path}")
            else:
                print("❌ Selección fuera de rango")

        except ValueError:
            print("❌ Ingresa un número válido")
        except Exception as e:
            print(f"❌ Error: {e}")
            import traceback
            traceback.print_exc()

    except Exception as e:
        print(f"❌ Error general: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main_standalone()