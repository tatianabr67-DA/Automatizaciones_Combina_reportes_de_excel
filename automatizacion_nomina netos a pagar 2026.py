import os
import sys
import pandas as pd
import tkinter as tk
from tkinter import simpledialog, messagebox
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

# =============================================================================
# 0. INTERFAZ INTERACTIVA Y LIMPIEZA DE TKINTER
# =============================================================================
root = tk.Tk()
root.withdraw() 
root.attributes("-topmost", True)

num_nomina = simpledialog.askstring("Control de Nómina", "Introduce el número de nómina a procesar (ej. 30):")

if not num_nomina:
    messagebox.showwarning("Proceso Cancelado", "Proceso cancelado por el usuario.")
    root.destroy()
    sys.exit()

num_nomina = num_nomina.strip()

# =============================================================================
# 1. CONFIGURACIÓN DE RUTAS Y BÚSQUEDA DINÁMICA
# =============================================================================
# Obtener la carpeta donde está guardado este script .py actualmente
directorio_actual = os.path.dirname(os.path.abspath(__file__))

# Definimos que la ruta de guardado sea EXACTAMENTE donde está el script
ruta_automatizacion = directorio_actual

# Lista de posibles nombres para los archivos de entrada
nombres_exportfile = ["ExportFile.xls", "ExportFile.xlsx"]
nombres_deptos = [
    "Empleados_por_Departamento_limpio.xlsx", 
    "Empleados por Departamento.xls", 
    "Empleados_por_Departamento.xlsx",
    "Empleados por Departamento.xlsx"
]

def buscar_archivo(lista_nombres):
    # Buscar solo en la carpeta donde está corriendo el script
    for nombre in lista_nombres:
        ruta = os.path.join(directorio_actual, nombre)
        if os.path.exists(ruta):
            return ruta
    return None

archivo_netos_in = buscar_archivo(nombres_exportfile)
archivo_deptos_in = buscar_archivo(nombres_deptos)

nombre_salida = f"Nómina #{num_nomina} - netos a pagar.xlsx"
archivo_salida = os.path.join(ruta_automatizacion, nombre_salida)

# =============================================================================
# VALIDACIÓN PREVIA DE ARCHIVOS
# =============================================================================
if not archivo_netos_in:
    messagebox.showerror("Error de Ruta", "No se encontró el archivo 'ExportFile.xls' o 'ExportFile.xlsx' en esta carpeta.")
    root.destroy()
    sys.exit()

if not archivo_deptos_in:
    messagebox.showerror("Error de Ruta", "No se encontró el archivo de empleados por departamento en esta carpeta.")
    root.destroy()
    sys.exit()

try:
    # Función de carga adaptable a .xls y .xlsx
    def cargar_excel(ruta, header):
        if ruta.endswith('.xls'):
            try:
                return pd.read_excel(ruta, header=header, engine='xlrd')
            except Exception:
                return pd.read_excel(ruta, header=header)
        else:
            return pd.read_excel(ruta, header=header, engine='openpyxl')

    # =============================================================================
    # PESTAÑA 2: BASE DE EMPLEADOS POR DEPTO
    # =============================================================================
    df_deptos_raw = cargar_excel(archivo_deptos_in, header=0)
    df_deptos_raw.columns = [str(col).strip() for col in df_deptos_raw.columns]
    
    registros_empleados = []
    
    for index, fila in df_deptos_raw.iterrows():
        celda_num = str(fila.iloc[0]).strip() if pd.notna(fila.iloc[0]) else ""
        celda_depto = str(fila.iloc[1]).strip() if pd.notna(fila.iloc[1]) else ""
        celda_nombre = str(fila.iloc[2]).strip() if pd.notna(fila.iloc[2]) else ""
        celda_puesto = str(fila.iloc[3]).strip() if pd.notna(fila.iloc[3]) else ""
        celda_ingreso = str(fila.iloc[5]).strip() if (len(fila) > 5 and pd.notna(fila.iloc[5])) else ""
        celda_ciudad = str(fila.iloc[6]).strip() if (len(fila) > 6 and pd.notna(fila.iloc[6])) else ""
        
        num_limpio = celda_num.split('.')[0]
        
        if num_limpio.isdigit() and celda_nombre != "" and "Unnamed" not in celda_nombre:
            num_emp = int(num_limpio)
            ciudad = celda_ciudad.upper() if celda_ciudad else ""
            if not ciudad:
                dept_check = celda_depto.lower()
                if "admin" in dept_check:
                    ciudad = "TIJUANA"
                elif "almacen" in dept_check or "almacén" in dept_check:
                    ciudad = "SAN QUINTIN"
                elif "calidad" in dept_check or "produc" in dept_check:
                    ciudad = "ZAMORA"
                else:
                    ciudad = "TIJUANA"
            
            registros_empleados.append({
                "Número": num_emp,
                "Departamento": celda_depto,
                "Nombre": celda_nombre,
                "Puesto": celda_puesto,
                "Ingreso": celda_ingreso,
                "Ciudad": ciudad
            })

    columnas_requeridas = ["Número", "Departamento", "Nombre", "Puesto", "Ingreso", "Ciudad"]
    if registros_empleados:
        df_deptos_final = pd.DataFrame(registros_empleados)
        df_deptos_final = df_deptos_final[columnas_requeridas]
    else:
        df_deptos_final = pd.DataFrame(columns=columnas_requeridas)

    # =============================================================================
    # PESTAÑA 1: EXPORTFILE (Cálculos Base)
    # =============================================================================
    df_netos = cargar_excel(archivo_netos_in, header=1)
    df_netos.columns = [str(col).strip() for col in df_netos.columns]
    
    df_netos["Número"] = pd.to_numeric(df_netos["Número"], errors='coerce').fillna(0).astype(int)
    for col in ["Percepciones", "Deducciones", "Neto"]:
        if col in df_netos.columns:
            df_netos[col] = pd.to_numeric(df_netos[col], errors='coerce').fillna(0)
            
    df_netos["A pagar"] = df_netos.apply(
        lambda r: r["Neto"] if str(r.get("Finiquito", "")).strip() == "Normal" else 0.0, axis=1
    )
    
    if not df_deptos_final.empty:
        df_deptos_unique = df_deptos_final.drop_duplicates(subset=["Número"])
        df_netos = df_netos.merge(df_deptos_unique[["Número", "Ciudad"]], on="Número", how="left")
    else:
        df_netos["Ciudad"] = None
        
    df_netos["Ciudad"] = df_netos["Ciudad"].fillna("ZAMORA LAYOFF")

    # =============================================================================
    # ESCRITURA Y FORMATEO AVANZADO CON OPENPYXL
    # =============================================================================
    with pd.ExcelWriter(archivo_salida, engine='openpyxl') as writer:
        df_netos.to_excel(writer, sheet_name="ExportFile", index=False)
        df_deptos_final.to_excel(writer, sheet_name="Empleados por Depto", index=False)
        
        workbook = writer.book
        ws_netos = workbook["ExportFile"]
        
        amarillo_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        azul_totales_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
        
        fuente_negrita = Font(name="Calibri", size=11, bold=True)
        fuente_regular = Font(name="Calibri", size=11, bold=False)
        
        borde_delgado = Side(border_style="thin", color="D9D9D9")
        borde_top_double = Border(top=borde_delgado, bottom=Side(border_style="double", color="000000"))
        
        ws_netos["H1"].fill = amarillo_fill
        ws_netos["H1"].font = fuente_negrita
        ws_netos["I1"].fill = amarillo_fill
        ws_netos["I1"].font = fuente_negrita
        
        ws_netos.freeze_panes = "A2"
        ultimo_empleado_row = ws_netos.max_row 
        
        for row in range(2, ultimo_empleado_row + 1):
            ws_netos[f"C{row}"].number_format = "$#,##0.00"
            ws_netos[f"D{row}"].number_format = "$#,##0.00"
            ws_netos[f"E{row}"].number_format = "$#,##0.00"
            ws_netos[f"H{row}"].number_format = "$#,##0.00"
            ws_netos[f"A{row}"].number_format = "0"
            ws_netos[f"A{row}"].alignment = Alignment(horizontal="left")

        # TOTAL PAYROLL
        r_tot = ultimo_empleado_row + 1 
        ws_netos[f"A{r_tot}"] = f"=COUNT(A2:A{ultimo_empleado_row})"
        ws_netos[f"B{r_tot}"] = "TOTAL PAYROLL"
        ws_netos[f"C{r_tot}"] = f"=SUM(C2:C{ultimo_empleado_row})"
        ws_netos[f"D{r_tot}"] = f"=SUM(D2:D{ultimo_empleado_row})"
        ws_netos[f"E{r_tot}"] = f"=SUM(E2:E{ultimo_empleado_row})"
        ws_netos[f"H{r_tot}"] = f"=SUM(H2:H{ultimo_empleado_row})"
        
        for col in ["A", "B", "C", "D", "E", "F", "G", "H", "I"]:
            cell = ws_netos[f"{col}{r_tot}"]
            cell.fill = azul_totales_fill
            cell.font = fuente_negrita
            if col in ["C", "D", "E", "H"]:
                cell.number_format = "$#,##0.00"
            elif col == "A":
                cell.number_format = "0"
                cell.alignment = Alignment(horizontal="left")

        # TOTAL PAYMENT FILE FOR DIANA
        r_dia = r_tot + 4 
        ws_netos[f"B{r_dia}"] = "TOTAL PAYMENT FILE FOR DIANA"
        ws_netos[f"B{r_dia}"].fill = azul_totales_fill
        ws_netos[f"B{r_dia}"].font = fuente_negrita
        
        ciudades_resumen = ["ZAMORA", "TIJUANA", "SAN QUINTIN"]
        
        for i, cd in enumerate(ciudades_resumen):
            curr_r = r_dia + 1 + i 
            ws_netos[f"A{curr_r}"] = f"=COUNTIF($I$2:$I${ultimo_empleado_row}, B{curr_r})"
            ws_netos[f"B{curr_r}"] = cd
            ws_netos[f"C{curr_r}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{curr_r}, C$2:C${ultimo_empleado_row})"
            ws_netos[f"D{curr_r}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{curr_r}, D$2:D${ultimo_empleado_row})"
            ws_netos[f"E{curr_r}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{curr_r}, E$2:E${ultimo_empleado_row})"
            
            ws_netos[f"A{curr_r}"].number_format = "0"
            ws_netos[f"A{curr_r}"].alignment = Alignment(horizontal="left")
            ws_netos[f"C{curr_r}"].number_format = "$#,##0.00"
            ws_netos[f"D{curr_r}"].number_format = "$#,##0.00"
            ws_netos[f"E{curr_r}"].number_format = "$#,##0.00"

        # LAYOFF AND CASH PAYMENTS
        r_lay = r_dia + len(ciudades_resumen) + 1 
        ws_netos[f"B{r_lay}"] = "LAYOFF AND CASH PAYMENTS"
        ws_netos[f"B{r_lay}"].fill = azul_totales_fill
        ws_netos[f"B{r_lay}"].font = fuente_negrita
        
        r_lay_val = r_lay + 1 
        ws_netos[f"A{r_lay_val}"] = f"=COUNTIF($I$2:$I${ultimo_empleado_row}, B{r_lay_val})"
        ws_netos[f"B{r_lay_val}"] = "ZAMORA LAYOFF"
        ws_netos[f"C{r_lay_val}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{r_lay_val}, C$2:C${ultimo_empleado_row})"
        ws_netos[f"D{r_lay_val}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{r_lay_val}, D$2:D${ultimo_empleado_row})"
        ws_netos[f"E{r_lay_val}"] = f"=SUMIF($I$2:$I${ultimo_empleado_row}, $B{r_lay_val}, E$2:E${ultimo_empleado_row})"
        ws_netos[f"F{r_lay_val}"] = "Deposit to Antonio"
        
        ws_netos[f"A{r_lay_val}"].number_format = "0"
        ws_netos[f"A{r_lay_val}"].alignment = Alignment(horizontal="left")
        ws_netos[f"C{r_lay_val}"].number_format = "$#,##0.00"
        ws_netos[f"D{r_lay_val}"].number_format = "$#,##0.00"
        ws_netos[f"E{r_lay_val}"].number_format = "$#,##0.00"

        # GRAN TOTAL
        r_gran_tot = r_lay_val + 1 
        ws_netos[f"C{r_gran_tot}"] = f"=SUM(C{r_dia+1}:C{r_gran_tot-1})"
        ws_netos[f"D{r_gran_tot}"] = f"=SUM(D{r_dia+1}:D{r_gran_tot-1})"
        ws_netos[f"E{r_gran_tot}"] = f"=SUM(E{r_dia+1}:E{r_gran_tot-1})"
        
        for col in ["C", "D", "E"]:
            ws_netos[f"{col}{r_gran_tot}"].font = fuente_negrita
            ws_netos[f"{col}{r_gran_tot}"].number_format = "$#,##0.00"
            ws_netos[f"{col}{r_gran_tot}"].border = borde_top_double

        # VALIDACIÓN
        r_valida = r_gran_tot + 1 
        ws_netos[f"C{r_valida}"] = f"=C{r_tot}-C{r_gran_tot}"
        ws_netos[f"D{r_valida}"] = f"=D{r_tot}-D{r_gran_tot}"
        ws_netos[f"E{r_valida}"] = f"=E{r_tot}-E{r_gran_tot}"
        
        for col in ["C", "D", "E"]:
            ws_netos[f"{col}{r_valida}"].font = fuente_regular
            ws_netos[f"{col}{r_valida}"].number_format = "0.00"
            
        ws_deptos = workbook["Empleados por Depto"]
        ws_deptos.freeze_panes = "A2"

    messagebox.showinfo("¡Éxito!", f"Reporte generado con éxito en:\n{archivo_salida}")

except Exception as e:
    messagebox.showerror("Error Inesperado", f"Ocurrió un error durante la ejecución:\n{str(e)}")

finally:
    root.destroy()