from flask import Flask, render_template, request, send_from_directory
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
import base64
import io

app = Flask(__name__)

DB_FILE = "data/clientes.xlsx"
OUTPUT_FILE = "data/registro_firmas.xlsx"

@app.route('/', methods=['GET','POST'])
def index():
    if request.method == 'POST':
        cedula = request.form['cedula']
        wb = load_workbook(DB_FILE)
        ws = wb.active
        datos=None
        for row in ws.iter_rows(values_only=True):
            if str(row[0])==cedula:
                datos=row
                break
        if not datos:
            return "Documento no encontrado"
        nombre,telefono,correo=datos[1],datos[2],datos[3]
        return render_template('form.html',cedula=cedula,nombre=nombre,telefono=telefono,correo=correo)
    return render_template('form.html',cedula="",nombre="",telefono="",correo="")

@app.route('/guardar', methods=['POST'])
def guardar():
    cedula=request.form['cedula']
    nombre=request.form['nombre']
    telefono=request.form['telefono']
    correo=request.form['correo']
    firma_data=request.form['firma']
    firma_bytes=base64.b64decode(firma_data.split(",")[1])
    firma_image=io.BytesIO(firma_bytes)
    wb=load_workbook(OUTPUT_FILE)
    ws=wb.active
    last=ws.max_row+1
    ws.cell(last,1).value=cedula
    ws.cell(last,2).value=nombre
    ws.cell(last,3).value=telefono
    ws.cell(last,4).value=correo
    img=XLImage(firma_image)
    img.width=150
    img.height=60
    ws.add_image(img,f"E{last}")
    wb.save(OUTPUT_FILE)
    return "Firma guardada con éxito"

@app.route('/static/<path:path>')
def send_static(path):
    return send_from_directory('static', path)

if __name__=='__main__':
    app.run(host='0.0.0.0',port=5000)
