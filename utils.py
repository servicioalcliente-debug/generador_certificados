import openpyxl
from docx import Document
from docx.text.paragraph import Paragraph
import os
import tempfile
import datetime

def obtener_fecha_expedicion_actual():
    meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    hoy = datetime.date.today()
    dia = f"{hoy.day:02d}"
    mes = meses[hoy.month - 1]
    anio = hoy.year
    return f"{dia} días del mes de {mes} de {anio}"

def reemplazar_texto_en_todo_el_documento(doc, clave, valor):
    # Recolectar todos los elementos w:p del cuerpo principal
    elementos_p = list(doc.element.xpath('.//w:p'))
    
    # Recolectar elementos w:p de todos los encabezados y pies de página
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header is not None and hasattr(header, '_element') and header._element is not None:
                elementos_p.extend(header._element.xpath('.//w:p'))
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer is not None and hasattr(footer, '_element') and footer._element is not None:
                elementos_p.extend(footer._element.xpath('.//w:p'))

    # Procesar cada párrafo encontrado
    for p_element in elementos_p:
        p = Paragraph(p_element, doc)
        if clave in p.text:
            reemplazado = False
            # Intentar reemplazar preservando formato a nivel de run
            for run in p.runs:
                if clave in run.text:
                    run.text = run.text.replace(clave, valor)
                    reemplazado = True
            
            # Si la etiqueta está dividida en varios runs
            if not reemplazado:
                texto_modificado = p.text.replace(clave, valor)
                if p.runs:
                    p.runs[0].text = texto_modificado
                    for i in range(1, len(p.runs)):
                        p.runs[i].text = ""

def generar_certificado_docx(cedula_buscada, excel_path, template_path):
    # Leer el Excel directamente con openpyxl para evitar el error de instalación de pandas
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    
    # Leer encabezados (primera fila)
    header = [str(cell.value).upper().strip() if cell.value else "" for cell in ws[1]]
    
    if 'CEDULA' not in header or 'NOMBRE' not in header:
        raise ValueError("El archivo Excel debe tener las columnas 'CEDULA' y 'NOMBRE' en la primera fila.")
        
    idx_cedula = header.index('CEDULA')
    idx_nombre = header.index('NOMBRE')
    
    idx_fecha_fin = None
    if 'FECHA FIN' in header:
        idx_fecha_fin = header.index('FECHA FIN')
    elif 'FECHA' in header:
        idx_fecha_fin = header.index('FECHA')
    
    cedula_buscada = str(cedula_buscada).strip()
    nombre_encontrado = None
    fecha_encontrada = ""
    
    # Buscar el registro fila por fila
    for row in ws.iter_rows(min_row=2, values_only=True):
        val_cedula = str(row[idx_cedula]).strip() if row[idx_cedula] is not None else ""
        # Manejar caso en el que la cédula viene como decimal de Excel (ej: 12345.0)
        if val_cedula.endswith(".0"):
            val_cedula = val_cedula[:-2]
            
        if val_cedula == cedula_buscada:
            nombre_encontrado = str(row[idx_nombre]).strip() if row[idx_nombre] is not None else ""
            
            if idx_fecha_fin is not None:
                val_fecha = row[idx_fecha_fin]
                if val_fecha:
                    # Si es un objeto de fecha de Excel, formatearlo
                    if hasattr(val_fecha, 'strftime'):
                        fecha_encontrada = val_fecha.strftime("%d/%m/%Y")
                    else:
                        # Limpiar posible hora adjunta si viene como string
                        fecha_encontrada = str(val_fecha).split()[0].strip()
            break
            
    if not nombre_encontrado:
        return None # No se encontró la cédula
        
    # Abrir el documento Word
    doc = Document(template_path)
    
    # Reemplazar la etiqueta {{NOMBRE}} por el nombre real
    etiqueta = "{{NOMBRE}}"
    reemplazar_texto_en_todo_el_documento(doc, etiqueta, nombre_encontrado)
    
    # Reemplazar la etiqueta {{FECHA FIN}} por la fecha real
    if fecha_encontrada:
        etiqueta_fecha = "{{FECHA FIN}}"
        reemplazar_texto_en_todo_el_documento(doc, etiqueta_fecha, fecha_encontrada)
        
    # Reemplazar la etiqueta {{CEDULA}} por la cédula real
    etiqueta_cedula = "{{CEDULA}}"
    reemplazar_texto_en_todo_el_documento(doc, etiqueta_cedula, cedula_buscada)
    
    # Reemplazar la fecha de expedición
    etiqueta_expedicion = "{{FECHA EXPEDICION}}"
    fecha_expedicion = obtener_fecha_expedicion_actual()
    reemplazar_texto_en_todo_el_documento(doc, etiqueta_expedicion, fecha_expedicion)
    
    # Guardar en un archivo temporal
    temp_dir = tempfile.gettempdir()
    output_filename = f"certificado_{cedula_buscada}.docx"
    output_path = os.path.join(temp_dir, output_filename)
    
    doc.save(output_path)
    
    return output_path

def generar_documento_manual(cedula, nombre, fecha, template_path):
    doc = Document(template_path)
    
    # Reemplazar la etiqueta {{NOMBRE}} por el nombre real
    etiqueta_nombre = "{{NOMBRE}}"
    reemplazar_texto_en_todo_el_documento(doc, etiqueta_nombre, str(nombre).strip())
    
    # Reemplazar la etiqueta {{FECHA FIN}} por la fecha real
    if fecha:
        etiqueta_fecha = "{{FECHA FIN}}"
        reemplazar_texto_en_todo_el_documento(doc, etiqueta_fecha, str(fecha).strip())
        
    # Reemplazar la etiqueta {{CEDULA}} por la cédula real
    etiqueta_cedula = "{{CEDULA}}"
    reemplazar_texto_en_todo_el_documento(doc, etiqueta_cedula, str(cedula).strip())
    
    # Reemplazar la fecha de expedición
    etiqueta_expedicion = "{{FECHA EXPEDICION}}"
    fecha_expedicion = obtener_fecha_expedicion_actual()
    reemplazar_texto_en_todo_el_documento(doc, etiqueta_expedicion, fecha_expedicion)
    
    # Guardar en un archivo temporal
    temp_dir = tempfile.gettempdir()
    output_filename = f"documento_{cedula}.docx"
    output_path = os.path.join(temp_dir, output_filename)
    
    doc.save(output_path)
    
    return output_path

