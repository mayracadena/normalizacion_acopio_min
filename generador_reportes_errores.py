import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

try:
    import customtkinter as ctk
    HAS_CTK = True
except ImportError:
    HAS_CTK = False

class ErrorReportApp:
    def __init__(self, root):
        self.root = root
        if HAS_CTK:
            ctk.set_appearance_mode("Light")
            ctk.set_default_color_theme("dark-blue")
            self.root.title("Generador de Reportes de Errores - Ministerio")
            self.root.geometry("700x450")
            self.root.resizable(False, False)
            self.setup_ui_ctk()
        else:
            self.root.title("Generador de Reportes de Errores - Ministerio")
            self.root.geometry("700x450")
            self.root.configure(bg="#f0f2f5")
            self.setup_ui_tk()
            
        self.ruta_preprocesamiento = ""
        self.ruta_consolidado = ""

    def setup_ui_ctk(self):
        # Header
        header_frame = ctk.CTkFrame(self.root, fg_color="#002060", corner_radius=0)
        header_frame.pack(fill="x", pady=(0, 20))
        title = ctk.CTkLabel(header_frame, text="Consolidador de Errores Institucional", 
                             font=ctk.CTkFont(size=20, weight="bold"), text_color="white")
        title.pack(pady=15)

        # Main frame
        main_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        main_frame.pack(fill="both", expand=True, padx=40)

        # File 1: Preprocesamiento
        self.lbl_prep = ctk.CTkLabel(main_frame, text="Archivo Preprocesamiento (Errores Fechas/Periodos):", font=ctk.CTkFont(weight="bold"))
        self.lbl_prep.pack(anchor="w")
        
        frame_prep = ctk.CTkFrame(main_frame, fg_color="transparent")
        frame_prep.pack(fill="x", pady=(5, 15))
        self.ent_prep = ctk.CTkEntry(frame_prep, width=500, state="disabled")
        self.ent_prep.pack(side="left", padx=(0, 10))
        btn_prep = ctk.CTkButton(frame_prep, text="Examinar", command=self.buscar_preprocesamiento, width=100)
        btn_prep.pack(side="left")

        # File 2: Consolidado
        self.lbl_cons = ctk.CTkLabel(main_frame, text="Archivo Consolidado (No Match Liquidación):", font=ctk.CTkFont(weight="bold"))
        self.lbl_cons.pack(anchor="w")
        
        frame_cons = ctk.CTkFrame(main_frame, fg_color="transparent")
        frame_cons.pack(fill="x", pady=(5, 25))
        self.ent_cons = ctk.CTkEntry(frame_cons, width=500, state="disabled")
        self.ent_cons.pack(side="left", padx=(0, 10))
        btn_cons = ctk.CTkButton(frame_cons, text="Examinar", command=self.buscar_consolidado, width=100)
        btn_cons.pack(side="left")

        # Generate Button
        self.btn_generar = ctk.CTkButton(main_frame, text="Generar Reporte Consolidado", 
                                         font=ctk.CTkFont(size=14, weight="bold"), 
                                         height=40, command=self.generar_reporte)
        self.btn_generar.pack(pady=(10, 20))

        # Status Label
        self.lbl_status = ctk.CTkLabel(main_frame, text="Esperando archivos...", text_color="#555555")
        self.lbl_status.pack()

    def setup_ui_tk(self):
        # Fallback to standard tkinter if customtkinter is not installed
        import tkinter.font as tkfont
        
        title_font = tkfont.Font(family="Helvetica", size=16, weight="bold")
        bold_font = tkfont.Font(family="Helvetica", size=10, weight="bold")

        # Header
        header = tk.Frame(self.root, bg="#002060", height=60)
        header.pack(fill="x", pady=(0, 20))
        header.pack_propagate(False)
        tk.Label(header, text="Consolidador de Errores Institucional", bg="#002060", fg="white", font=title_font).pack(pady=15)

        main_frame = tk.Frame(self.root, bg="#f0f2f5")
        main_frame.pack(fill="both", expand=True, padx=40)

        # File 1
        tk.Label(main_frame, text="Archivo Preprocesamiento (Errores Fechas/Periodos):", bg="#f0f2f5", font=bold_font).pack(anchor="w")
        frame1 = tk.Frame(main_frame, bg="#f0f2f5")
        frame1.pack(fill="x", pady=(5, 15))
        
        self.sv_prep = tk.StringVar()
        tk.Entry(frame1, textvariable=self.sv_prep, width=70, state="readonly").pack(side="left", padx=(0, 10))
        tk.Button(frame1, text="Examinar", command=self.buscar_preprocesamiento, bg="#e0e0e0", width=12).pack(side="left")

        # File 2
        tk.Label(main_frame, text="Archivo Consolidado (No Match Liquidación):", bg="#f0f2f5", font=bold_font).pack(anchor="w")
        frame2 = tk.Frame(main_frame, bg="#f0f2f5")
        frame2.pack(fill="x", pady=(5, 25))

        self.sv_cons = tk.StringVar()
        tk.Entry(frame2, textvariable=self.sv_cons, width=70, state="readonly").pack(side="left", padx=(0, 10))
        tk.Button(frame2, text="Examinar", command=self.buscar_consolidado, bg="#e0e0e0", width=12).pack(side="left")

        # Generate Button
        tk.Button(main_frame, text="Generar Reporte Consolidado", font=bold_font, bg="#002060", fg="white", 
                  height=2, command=self.generar_reporte).pack(pady=(10, 20), fill="x", padx=150)

        self.lbl_status = tk.Label(main_frame, text="Esperando archivos...", bg="#f0f2f5", fg="#555555")
        self.lbl_status.pack()

    def update_entry(self, entry, text):
        if HAS_CTK:
            entry.configure(state="normal")
            entry.delete(0, tk.END)
            entry.insert(0, text)
            entry.configure(state="disabled")
        else:
            if entry == self.ent_prep:
                self.sv_prep.set(text)
            else:
                self.sv_cons.set(text)

    def update_status(self, text, color="black"):
        if HAS_CTK:
            self.lbl_status.configure(text=text, text_color=color)
        else:
            self.lbl_status.config(text=text, fg=color)
        self.root.update()

    def buscar_preprocesamiento(self):
        ruta = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if ruta:
            self.ruta_preprocesamiento = ruta
            self.update_entry(self.ent_prep if HAS_CTK else self.sv_prep, ruta)

    def buscar_consolidado(self):
        ruta = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if ruta:
            self.ruta_consolidado = ruta
            self.update_entry(self.ent_cons if HAS_CTK else self.sv_cons, ruta)

    def extraer_nit_empresa(self, nombre_archivo):
        if not nombre_archivo or str(nombre_archivo).strip() == "" or str(nombre_archivo) == "nan" or str(nombre_archivo) == "N/A":
            return "N/A"
        
        # Obtener solo el nombre del archivo si es una ruta
        if "/" in str(nombre_archivo):
            nombre_archivo = str(nombre_archivo).split("/")[-1]
        elif "\\" in str(nombre_archivo):
            nombre_archivo = str(nombre_archivo).split("\\")[-1]
            
        partes = str(nombre_archivo).split('-')
        if len(partes) >= 3:
            return f"{partes[0]}-{partes[1]}-{partes[2]}"
        return str(nombre_archivo)

    def extraer_errores_fila(self, row, columnas_error):
        errores = []
        for col in columnas_error:
            val = row[col]
            if pd.notna(val) and str(val).strip() != "" and str(val).strip().upper() not in ["FALSE", "0", "NO"]:
                nombre_limpio = str(col).replace("(E)", "").strip()
                errores.append(nombre_limpio)
        return " | ".join(errores)

    def procesar_hoja_errores(self, ruta, nombre_hoja):
        try:
            df = pd.read_excel(ruta, sheet_name=nombre_hoja)
            cols_error = [c for c in df.columns if str(c).startswith("(E)")]
            
            # Identificar las columnas base dinámicamente si existen
            col_source = next((c for c in df.columns if "Source.Name" in str(c) or "Archivo" in str(c)), None)
            col_comprobante = next((c for c in df.columns if "COMPROBANTE DE PAGO" in str(c).upper()), None)
            col_nit_comp = next((c for c in df.columns if "AGENTE COMPRADOR" in str(c).upper()), None)
            col_nit_prov = next((c for c in df.columns if "PROVEEDOR DE LECHE" in str(c).upper()), None)

            registros = []
            
            if cols_error:
                for _, row in df.iterrows():
                    errores_encontrados = self.extraer_errores_fila(row, cols_error)
                    if errores_encontrados:
                        archivo_origen = str(row[col_source]) if col_source else "N/A"
                        registros.append({
                            "Archivo Origen": archivo_origen,
                            "Comprobante de Pago": row[col_comprobante] if col_comprobante else "N/A",
                            "NIT Empresa": self.extraer_nit_empresa(archivo_origen),
                            "NIT Proveedor": row[col_nit_prov] if col_nit_prov else "N/A",
                            "Hoja de Origen": nombre_hoja,
                            "Tipo de Error": errores_encontrados
                        })
            else:
                # Try to find columns indicating error description
                col_tipo_err = next((c for c in df.columns if "Tipo de Error" in str(c)), None)
                col_desc = next((c for c in df.columns if "Descripci" in str(c)), None)
                col_prob = next((c for c in df.columns if "Problema" in str(c)), None)
                col_valor_orig = next((c for c in df.columns if "Valor Original" in str(c)), None)
                col_valor_norm = next((c for c in df.columns if "Valor Normalizado" in str(c)), None)
                
                if col_source and (col_tipo_err or col_desc or col_prob):
                    for _, row in df.iterrows():
                        partes_error = []
                        if col_tipo_err and pd.notna(row[col_tipo_err]):
                            partes_error.append(str(row[col_tipo_err]).strip())
                        if col_prob and pd.notna(row[col_prob]) and str(row[col_prob]).strip() not in partes_error:
                            partes_error.append(str(row[col_prob]).strip())
                        if col_desc and pd.notna(row[col_desc]) and str(row[col_desc]).strip() not in partes_error:
                            partes_error.append(str(row[col_desc]).strip())
                            
                        tipo_error_final = " - ".join([p for p in partes_error if p])
                        if tipo_error_final:
                            detalles = []
                            if col_valor_orig and pd.notna(row[col_valor_orig]) and str(row[col_valor_orig]).strip() != "":
                                detalles.append(f"Original: {str(row[col_valor_orig]).strip()}")
                            if col_valor_norm and pd.notna(row[col_valor_norm]) and str(row[col_valor_norm]).strip() != "":
                                detalles.append(f"Normalizado: {str(row[col_valor_norm]).strip()}")
                                
                            if detalles:
                                tipo_error_final += f" ({' | '.join(detalles)})"
                                
                            archivo_origen = str(row[col_source]) if col_source else "N/A"
                            registros.append({
                                "Archivo Origen": archivo_origen,
                                "Comprobante de Pago": row[col_comprobante] if col_comprobante else "N/A",
                                "NIT Empresa": self.extraer_nit_empresa(archivo_origen),
                                "NIT Proveedor": row[col_nit_prov] if col_nit_prov else "N/A",
                                "Hoja de Origen": nombre_hoja,
                                "Tipo de Error": tipo_error_final
                            })

            return registros
        except Exception as e:
            print(f"Error procesando {nombre_hoja}: {e}")
            return []

    def procesar_preprocesamiento(self):
        registros = []
        if not self.ruta_preprocesamiento:
            return registros
        
        self.update_status(f"Procesando archivo de preprocesamiento...")
        registros.extend(self.procesar_hoja_errores(self.ruta_preprocesamiento, "ERRORES FECHAS"))
        registros.extend(self.procesar_hoja_errores(self.ruta_preprocesamiento, "ERRORES PERIODO LIQUIDADO"))
        return registros

    def procesar_consolidado(self):
        registros = []
        if not self.ruta_consolidado:
            return registros

        self.update_status(f"Procesando archivo consolidado...")
        try:
            df = pd.read_excel(self.ruta_consolidado, sheet_name="No_Match_Liquidacion")
            col_source = next((c for c in df.columns if "Source.Name" in str(c)), None)
            col_comprobante = next((c for c in df.columns if "COMPROBANTE DE PAGO" in str(c).upper()), None)
            col_nit_comp = next((c for c in df.columns if "AGENTE COMPRADOR" in str(c).upper()), None)
            col_nit_prov = next((c for c in df.columns if "PROVEEDOR DE LECHE" in str(c).upper()), None)

            for _, row in df.iterrows():
                archivo_origen = str(row[col_source]) if col_source else "N/A"
                registros.append({
                    "Archivo Origen": archivo_origen,
                    "Comprobante de Pago": row[col_comprobante] if col_comprobante else "N/A",
                    "NIT Empresa": self.extraer_nit_empresa(archivo_origen),
                    "NIT Proveedor": row[col_nit_prov] if col_nit_prov else "N/A",
                    "Hoja de Origen": "Consolidación (No Match)",
                    "Tipo de Error": "Llaves no cruzan (verificar espacios, comprobante o proveedor)"
                })
        except Exception as e:
            print(f"Error procesando Consolidado: {e}")
            
        return registros

    def agrupar_registros(self, registros):
        if not registros:
            return []
        df = pd.DataFrame(registros)
        cols_agrupacion = ["Archivo Origen", "NIT Empresa", "NIT Proveedor", "Hoja de Origen", "Tipo de Error"]
        
        def unir_comprobantes(series):
            valores = [str(x).strip() for x in series if pd.notna(x) and str(x).strip() != "" and str(x).strip() != "N/A"]
            if not valores:
                return "N/A"
            unicos = []
            for v in valores:
                if v not in unicos:
                    unicos.append(v)
            return "; ".join(unicos)

        df_agrupado = df.groupby(cols_agrupacion, as_index=False).agg({"Comprobante de Pago": unir_comprobantes})
        return df_agrupado[["Archivo Origen", "Comprobante de Pago", "NIT Empresa", "NIT Proveedor", "Hoja de Origen", "Tipo de Error"]].to_dict('records')

    def generar_reporte(self):
        if not self.ruta_preprocesamiento and not self.ruta_consolidado:
            messagebox.showwarning("Advertencia", "Debe seleccionar al menos un archivo para procesar.")
            return

        try:
            todos_registros = []
            todos_registros.extend(self.procesar_preprocesamiento())
            todos_registros.extend(self.procesar_consolidado())

            if not todos_registros:
                self.update_status("No se encontraron errores para consolidar.", "orange")
                messagebox.showinfo("Información", "No se encontraron registros con errores en los archivos seleccionados.")
                return

            self.update_status("Agrupando comprobantes y generando consolidado...")
            registros_agrupados = self.agrupar_registros(todos_registros)
            df_final = pd.DataFrame(registros_agrupados)

            # Ask user where to save
            default_name = f"Reporte_Errores_Consolidado_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            ruta_salida = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                initialfile=default_name,
                title="Guardar reporte consolidado",
                filetypes=[("Excel files", "*.xlsx")]
            )

            if not ruta_salida:
                self.update_status("Operación cancelada por el usuario.")
                return

            self.dar_formato_institucional(df_final, ruta_salida)
            self.update_status("¡Reporte generado con éxito!", "green" if HAS_CTK else "#008000")
            messagebox.showinfo("Éxito", f"El reporte fue guardado en:\n{ruta_salida}")

        except Exception as e:
            self.update_status(f"Error: {str(e)}", "red")
            messagebox.showerror("Error", f"Ha ocurrido un error inesperado:\n{str(e)}")

    def dar_formato_institucional(self, df, ruta_salida):
        # Usar openpyxl para darle formato bonito
        with pd.ExcelWriter(ruta_salida, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Reporte_Errores')
            workbook = writer.book
            worksheet = writer.sheets['Reporte_Errores']

            # Definir estilos institucionales
            fill_header = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
            font_header = Font(color="FFFFFF", bold=True, size=11)
            align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
            align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
            border_thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))

            # Aplicar estilos a encabezados
            for col_num, cell in enumerate(worksheet[1], 1):
                cell.fill = fill_header
                cell.font = font_header
                cell.alignment = align_center
                cell.border = border_thin

            # Aplicar estilos a las celdas de datos
            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.border = border_thin
                    if cell.column in [3, 4]: # NIT Empresa, NIT Proveedor
                        cell.alignment = align_center
                    else:
                        cell.alignment = align_left

            # Ajustar anchos de columna
            anchos = {
                'A': 50, # Archivo Origen
                'B': 25, # Comprobante de Pago
                'C': 25, # NIT Empresa
                'D': 20, # NIT Proveedor
                'E': 30, # Hoja de Origen
                'F': 60  # Tipo de Error
            }
            for col_letra, ancho in anchos.items():
                worksheet.column_dimensions[col_letra].width = ancho

            # Agregar filtro automático
            rango = f"A1:F{len(df)+1}"
            worksheet.auto_filter.ref = rango

if __name__ == "__main__":
    if HAS_CTK:
        app_root = ctk.CTk()
    else:
        app_root = tk.Tk()
        
    app = ErrorReportApp(app_root)
    app_root.mainloop()
