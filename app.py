from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import os
from utils import generar_certificado_docx, generar_documento_manual

app = Flask(__name__)
app.secret_key = "super_secret_key"

# Rutas a los archivos
EXCEL_20_HORAS = os.path.join("static", "curso_20.xlsx")
EXCEL_50_HORAS = os.path.join("static", "curso_50h.xlsx")
TEMPLATE_20_HORAS = os.path.join("static", "plantilla curso 20 horas.docx")
TEMPLATE_50_HORAS = os.path.join("static", "plantilla curso 50 horas.docx")
TEMPLATE_ACTA_20_HORAS = os.path.join("static", "Acta de Certificado 20 horas.docx")
TEMPLATE_ACTA_50_HORAS = os.path.join("static", "Acta de Certificado 50 horas.docx")

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        modo = request.form.get("modo", "automatico")
        tipo_documento = request.form.get("tipo_documento", "certificado")
        curso = request.form.get("curso")
        cedula = request.form.get("cedula")
        
        if not cedula or not curso:
            flash("Por favor, completa la cédula y el curso.", "warning")
            return redirect(url_for("index"))

        # Determinar la plantilla
        if tipo_documento == "certificado":
            template_path = TEMPLATE_20_HORAS if curso == "20" else TEMPLATE_50_HORAS
        else:
            template_path = TEMPLATE_ACTA_20_HORAS if curso == "20" else TEMPLATE_ACTA_50_HORAS
            
        excel_path = EXCEL_20_HORAS if curso == "20" else EXCEL_50_HORAS
            
        if not os.path.exists(template_path):
            flash(f"No se encuentra la plantilla ({template_path}).", "danger")
            return redirect(url_for("index"))

        try:
            if modo == "manual":
                nombre = request.form.get("nombre")
                fecha = request.form.get("fecha")
                if not nombre:
                    flash("En modo manual, el nombre es obligatorio.", "warning")
                    return redirect(url_for("index"))
                output_path = generar_documento_manual(cedula, nombre, fecha, template_path)
                return send_file(output_path, as_attachment=True, download_name=f"{tipo_documento.capitalize()}_{cedula}.docx")
            else:
                if not os.path.exists(excel_path):
                    flash(f"No se encuentra la base de datos para el curso de {curso} horas ({excel_path}).", "danger")
                    return redirect(url_for("index"))
                    
                output_path = generar_certificado_docx(cedula, excel_path, template_path)
                if output_path:
                    return send_file(output_path, as_attachment=True, download_name=f"{tipo_documento.capitalize()}_{cedula}.docx")
                else:
                    flash(f"No se encontró la cédula {cedula} en la base de datos del curso de {curso} horas.", "danger")
        except Exception as e:
            flash(f"Ocurrió un error: {str(e)}", "danger")
            
        return redirect(url_for("index"))

    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True, port=5001)
