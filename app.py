# ======================================  MODULO app.py   ====================================

# -------------------------------   LIBRERÍAS NECESARIAS ------------------------------------------------
from flask import Flask, render_template, request, redirect, url_for, session
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime, date
from collections import defaultdict
import csv
import os
import io
from flask import Flask, render_template, request, redirect, url_for, session, flash
import openpyxl
from io import BytesIO
import pandas as pd
from flask import request, redirect, url_for, flash, render_template
from flask import send_file, make_response
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from werkzeug.security import generate_password_hash, check_password_hash
from flask import Flask, render_template, request, redirect, url_for, session, jsonify
import smtplib
import time
from email.message import EmailMessage
# --------------------------------------------------------------------------------------------------------


app = Flask(__name__)
app.secret_key = 'clave_secreta_super_segura'  # Necesario para el login

# CONFIGURACIÓN DE LA BASE DE DATOS POSTGRESQL
# Reemplaza 'tu_usuario' y 'tu_contrasena' con los datos que pusiste al instalar PostgreSQL
app.config['SQLALCHEMY_DATABASE_URI'] = 'postgresql://postgres:Mibero606487@localhost:5432/escolares'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

# ---------------------------- BASE DE DATOS Y SUS TABLAS -------------------------------------------------

# ----------- Definimos el modelo de la tabla alumnos para que Python la entienda -------------------------
class Alumno(db.Model):
    __tablename__ = 'alumnos'
    id_alumno = db.Column(db.Integer, primary_key=True)
    apellido = db.Column(db.String(100), nullable=False)
    nombre = db.Column(db.String(100), nullable=False)
    sexo = db.Column(db.String(20))
    dni = db.Column(db.String(20), unique=True, nullable=False)
    cuil = db.Column(db.String(20))
    edad = db.Column(db.Integer)
    fecha_nacimiento = db.Column(db.Date)
    telefono = db.Column(db.String(30))
    correo = db.Column(db.String(150))
    direccion = db.Column(db.String(255))
    localidad = db.Column(db.String(100))
    escuela_anterior = db.Column(db.String(150))
    ape_padre = db.Column(db.String(100))
    dni_padre = db.Column(db.String(20))
    ape_madre = db.Column(db.String(100))
    dni_madre = db.Column(db.String(20))
    ape_tutor = db.Column(db.String(100))
    dni_tutor = db.Column(db.String(20))

# ------------------- Definimos el modelo de la tabla usuarios para que Python la entienda ---------------------
class Usuario(db.Model):
    __tablename__ = 'usuario'  # <-- Acá le dice que use la tabla 'usuario' que creaste en pgAdmin

    id = db.Column(db.Integer, primary_key=True)
    usuario = db.Column(db.String(80), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)
#----------------------------- FIN BASE DE DATOS Y SUS TABLAS -------------------------------------------------

#---------------------------- CURSOS --------------------------------------------------------
class Curso(db.Model):
    __tablename__ = 'cursos'
    
    id_curso = db.Column(db.Integer, primary_key=True)
    nombre_curso = db.Column(db.String(100), nullable=False)
    # Vinculamos con la tabla alumnos usando su clave primaria id_alumno
    id_alumno = db.Column(db.Integer, db.ForeignKey('alumnos.id_alumno'), nullable=False)
    especialidad = db.Column(db.String(100), nullable=False)
    turno = db.Column(db.String(50), nullable=False)
    anio_lectivo = db.Column(db.Integer, nullable=False) # <- NUEVO CAMPO
    factor_falta = db.Column(db.Numeric(3,2), default=0.5)
    
    # Esto nos permite acceder a los datos del alumno directamente desde el curso (ej: curso.alumno.apellido)
    alumno = db.relationship('Alumno', backref=db.backref('cursos', lazy=True))
# --------------------------------------------------------------------------------------------------------

# -------------------------------- ASISTENCIAS -----------------------------------------------------------
class Asistencia(db.Model):
    __tablename__ = 'asistencias' # O el nombre exacto que le pusiste en tu base de datos
    
    id_asistencia = db.Column(db.Integer, primary_key=True)
    id_curso = db.Column(db.Integer, db.ForeignKey('cursos.id_curso'), nullable=False)
    fecha = db.Column(db.Date, nullable=False)
    turno = db.Column(db.String(30), nullable=True)
    estado = db.Column(db.String(15), nullable=False) # 'P', 'A', 'T'
    observacion = db.Column(db.Text, nullable=True)
    id_usuario = db.Column(db.Integer, nullable=True) # Si registras qué usuario/preceptor cargó el dato
    activo = db.Column(db.Boolean, default=True) # Para marcar si el alumno está activo o no en el curso
    
    # Relación con la tabla cursos para acceder fácilmente a los datos del alumno y curso
    curso_rel = db.relationship('Curso', backref=db.backref('asistencias_curso', lazy=True))
# --------------------------------------------------------------------------------------------------------

#---------------------------------------- CALIFICACIONES ------------------------------------------------
class Calificacion(db.Model):
    __tablename__ = 'calificaciones'
    id_calificacion = db.Column(db.Integer, primary_key=True)
    id_curso = db.Column(db.Integer, db.ForeignKey('cursos.id_curso'), nullable=False)
    materia = db.Column(db.String(100), nullable=False)
    profesor = db.Column(db.String(100), nullable=True)
    
    trimestre_1 = db.Column(db.Float, nullable=True)
    trimestre_2 = db.Column(db.Float, nullable=True)
    trimestre_3 = db.Column(db.Float, nullable=True)
    promedio_parcial = db.Column(db.Float, nullable=True)
    diciembre = db.Column(db.Float, nullable=True)
    marzo = db.Column(db.Float, nullable=True)
    promedio_general = db.Column(db.Float, nullable=True)

    curso = db.relationship('Curso', backref=db.backref('calificaciones', lazy=True))
# --------------------------------------------------------------------------------------------------------

#---------------------------------------- DOCENTES Y ASIGNACIONES ------------------------------------------------
class Docente(db.Model):
    __tablename__ = 'docentes'
    id_docente = db.Column(db.Integer, primary_key=True)
    dni = db.Column(db.String(20), unique=True, nullable=False)
    apellido_nombre = db.Column(db.String(150), nullable=False)
    email = db.Column(db.String(150), nullable=False)

class AsignacionDocente(db.Model):
    __tablename__ = 'asignaciones_docentes'
    id_asignacion = db.Column(db.Integer, primary_key=True)
    id_docente = db.Column(db.Integer, db.ForeignKey('docentes.id_docente'), nullable=False)
    nombre_curso = db.Column(db.String(50), nullable=False) # Ej: "3° 1°"
    materia = db.Column(db.String(100), nullable=False)     # Ej: "Matemática"
    turno = db.Column(db.String(30), nullable=True)
    anio = db.Column(db.Integer, nullable=False)

    docente = db.relationship('Docente', backref=db.backref('asignaciones', lazy=True))
# --------------------------------------------------------------------------------------------------------

# ======================================================================================================
#                              FORMATEO DE FECHAS
# =======================================================================================================
def parsear_fecha(texto_fecha):
    if not texto_fecha:
        return None
    try:
        return datetime.strptime(texto_fecha.replace('/', '-'), '%d-%m-%Y').date()
    except ValueError:
        try:
            return datetime.strptime(texto_fecha, '%Y-%m-%d').date()
        except ValueError:
            return None

def formatear_fecha(fecha_obj):
    if not fecha_obj:
        return ''
    return fecha_obj.strftime('%d/%m/%Y')
#--------------------------------------------------------------------------------------------------------------

# ---------------------------- FUNCIONES AUXILIARES DE NORMALIZACIÓN DE TEXTOS --------------------------------
# Función para normalizar el texto de nombres y apellidos
def normalizar_texto(texto):
    if not texto:
        return ""
    # Palabras que deben ir en minúscula si están en medio de un apellido
    excepciones = {"de", "del", "la", "las", "los", "y", "da", "dos"}
    
    palabras = texto.strip().lower().split()
    resultado = []
    for i, palabra in enumerate(palabras):
        if palabra in excepciones and i > 0:
            resultado.append(palabra)
        else:
            resultado.append(palabra.capitalize())
    return " ".join(resultado)
#-----------------------------------------------------------------------------

# ------------------------- LOGIN Y REGISTROS DE USUARIOS ---------------------------------------------
# Clave secreta que manejarán únicamente Dirección y Secretaría
CLAVE_ADMIN_INSTITUCIONAL = "Secretaria2026*" 

# Ruta inicial
@app.route('/')
def home():
    return redirect(url_for('login'))

# Ruta del Login
@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None  # Variable para el mensaje de error
    if request.method == 'POST':
        nombre_usuario = request.form['usuario'].strip()
        password = request.form['password']
        
        # Buscamos el usuario en la base de datos
        user = Usuario.query.filter_by(usuario=nombre_usuario).first()
        
        # Verificamos si existe y si coincide la contraseña
        if user and check_password_hash(user.password, password):
            session['usuario'] = user.id  # Almacenamos el ID del usuario en la sesión
            return redirect(url_for('principal'))
        else:
            error = "Usuario o contraseña incorrectos."
            
    return render_template('login.html', error=error)
#--------------------------------------------------------------------------------------------------------

# ---------------------------------- REGISTRO DE USUARIOS ------------------------------------------------
# Ruta de Registro con Clave de Autorización
@app.route('/register', methods=['GET', 'POST'])
def register():
    error = None
    exito = None
    if request.method == 'POST':
        nombre_usuario = request.form['usuario'].strip()
        password = request.form['password']
        admin_code = request.form['admin_code'].strip()
        
        # 1. Validar la clave institucional
        if admin_code != CLAVE_ADMIN_INSTITUCIONAL:
            error = "La clave de Dirección/Secretaría es incorrecta."
        
        # 2. Verificar si el usuario ya existe
        elif Usuario.query.filter_by(usuario=nombre_usuario).first():
            error = "El nombre de usuario ya está registrado."
        
        else:
            # 3. Hashear la contraseña y guardar en la base de datos
            password_encriptada = generate_password_hash(password)
            nuevo_usuario = Usuario(usuario=nombre_usuario, password=password_encriptada)
            
            db.session.add(nuevo_usuario)
            db.session.commit()
            
            exito = "¡Usuario registrado con éxito!"
            
    return render_template('register.html', error=error, exito=exito)
#---------------------------------------------------------------------------------------------------|

#--------------------------------- PÁGINA PRINCIPAL ALUMNOS ------------------------------------------
# Ruta de la página principal (Menú con pestañas)
@app.route('/principal')
def principal():
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    # Consultamos todos los alumnos de la base de datos
    lista_alumnos = Alumno.query.order_by(Alumno.apellido.asc(), Alumno.nombre.asc()).all()
    return render_template('index.html', alumnos=lista_alumnos)
#---------------------------------------------------------------------------------------------------

# --------------------------- IMPORTAR ALUMNOS DESDE GOOGLE SHEETS ----------------------------------
# ----------------  Ruta para importar alumnos desde un archivo CSV ---------------------------------
@app.route('/importar_alumnos', methods=['GET', 'POST'])
def importar_alumnos():
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    if request.method == 'POST':
        if 'archivo_csv' not in request.files or request.files['archivo_csv'].filename == '':
            flash("No se seleccionó ningún archivo CSV válido.", "danger")
            return redirect(url_for('importar_alumnos'))
            
        archivo = request.files['archivo_csv']
        
        if archivo.filename == '':
            return "El archivo no tiene nombre. <a href='javascript:history.back()'>Volver</a>"
            
        if archivo and archivo.filename.endswith('.csv'):
            stream = io.StringIO(archivo.stream.read().decode("utf-8"), newline=None)
            csv_reader = csv.reader(stream)
            
            # Saltamos la cabecera (títulos)
            next(csv_reader, None) 
            
            registros_agregados = 0
            
            for fila in csv_reader:
                if len(fila) < 3:
                    continue
                    
                # 1. Validación estricta de DNI
                dni_ingresado = fila[2].strip() if len(fila) > 2 else ''
                dni_limpio = dni_ingresado.replace('.', '')
                
                if not dni_limpio.isdigit() or not (7 <= len(dni_limpio) <= 8):
                    continue # Salta los registros con DNI inválido
                
                # Verificamos duplicados por DNI
                existe = Alumno.query.filter_by(dni=dni_limpio).first()
                if existe:
                    continue
                
                # 2. NORMALIZACIÓN DE TEXTOS (Primera en mayúscula, resto en minúscula)
                apellido_limpio = fila[0].strip().title() if len(fila) > 0 and fila[0] else ''
                nombre_limpio = fila[1].strip().title() if len(fila) > 1 and fila[1] else ''
                
                # 3. Limpieza de CUIL (quitamos guiones y espacios por si vienen tipeados así)
                cuil_ingresado = fila[3].strip() if len(fila) > 3 else ''
                cuil_limpio = cuil_ingresado.replace('-', '').replace(' ', '')
                
                sexo = fila[4].strip() if len(fila) > 4 else 'Otro'
                edad_val = fila[5].strip() if len(fila) > 5 and fila[5].isdigit() else None
                fecha_texto = fila[6].strip() if len(fila) > 6 else ''
                
                telefono = fila[7].strip() if len(fila) > 7 else ''
                correo = fila[8].strip() if len(fila) > 8 else ''
                
                # Normalizamos localidad y dirección
                localidad = fila[9].strip().title() if len(fila) > 9 and fila[9] else ''
                direccion = fila[10].strip().title() if len(fila) > 10 and fila[10] else ''
                
                escuela_ant = fila[11].strip() if len(fila) > 11 else ''
                
                # Normalizamos apellidos de padres y tutores
                ape_padre = fila[12].strip().title() if len(fila) > 12 and fila[12] else ''
                dni_padre = fila[13].strip().replace('.', '') if len(fila) > 13 else ''
                
                ape_madre = fila[14].strip().title() if len(fila) > 14 and fila[14] else ''
                dni_madre = fila[15].strip().replace('.', '') if len(fila) > 15 else ''
                
                ape_tutor = fila[16].strip().title() if len(fila) > 16 and fila[16] else ''
                dni_tutor = fila[17].strip().replace('.', '') if len(fila) > 17 else ''

                # Creamos el objeto alumno totalmente normalizado
                nuevo = Alumno(
                    apellido=apellido_limpio,
                    nombre=nombre_limpio,
                    dni=dni_limpio,
                    cuil=cuil_limpio,
                    sexo=sexo,
                    edad=edad_val,
                    fecha_nacimiento=parsear_fecha(fecha_texto),
                    telefono=telefono,
                    correo=correo,
                    localidad=localidad,
                    direccion=direccion,
                    escuela_anterior=escuela_ant,
                    ape_padre=ape_padre,
                    dni_padre=dni_padre,
                    ape_madre=ape_madre,
                    dni_madre=dni_madre,
                    ape_tutor=ape_tutor,
                    dni_tutor=dni_tutor
                )
                db.session.add(nuevo)
                registros_agregados += 1
                
            db.session.commit()
           # Usamos flash para enviar el mensaje de éxito a la pantalla principal
            flash(f"¡Importación exitosa! Se procesaron y agregaron {registros_agregados} alumnos correctamente.", "success")
            return redirect(url_for('principal'))
            
    return render_template('importar.html')
# ----------------------------------------------------------------------------------------

# --------------------------  SECCIÓN ALUMNOS ------------------------------------------------
# Ruta para ver la ficha detallada de un alumno
@app.route('/alumno/<int:id_alumno>')
def detalle_alumno(id_alumno):
    if 'usuario' not in session:
        return redirect(url_for('login'))
    
    # Buscamos el alumno por su ID o mostramos un error 404 si no existe
    alumno = Alumno.query.get_or_404(id_alumno)
   # AQUÍ CONVERTIMOS LA FECHA PARA LA FICHA (DD/MM/AAAA o un guion si está vacía)
    fecha_str = alumno.fecha_nacimiento.strftime('%d/%m/%Y') if alumno.fecha_nacimiento else '-'
    
    # Le pasamos la variable fecha_str a la plantilla
    return render_template('detalle_alumno.html', alumno=alumno, fecha_str=fecha_str)
# --------------------------------------------------------------------------------------------------

# -------------------------------- NUEVO ALUMNO ------------------------------------------------
# Ruta para crear un nuevo alumno
@app.route('/alumno/nuevo', methods=['GET', 'POST'])
def nuevo_alumno():
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    if request.method == 'POST':
        # 1. Validación de DNI (Se hace al empezar el POST)
        dni_ingresado = request.form.get('dni', '').strip()
        dni_limpio = dni_ingresado.replace('.', '')
        
        if not dni_limpio.isdigit() or not (7 <= len(dni_limpio) <= 8):
            error_msg = "El DNI debe contener solo números (entre 7 y 8 dígitos)."
            # Recargamos el formulario pasándole el error y conservando lo que escribió
            return render_template('form_alumno.html', alumno=None, error=error_msg, fecha_str=request.form.get('fecha_nacimiento', ''))
        
        nuevo = Alumno(
            apellido=normalizar_texto(request.form['apellido']),
            nombre=normalizar_texto(request.form['nombre']),
            sexo=request.form['sexo'],
            dni = dni_limpio,
            cuil=request.form['cuil'],
            edad=request.form['edad'] if request.form['edad'] else None,
            fecha_nacimiento=parsear_fecha(request.form['fecha_nacimiento']),
            telefono=request.form['telefono'],
            correo=request.form['correo'],
            direccion=normalizar_texto(request.form['direccion']),
            localidad=normalizar_texto(request.form['localidad']),
            escuela_anterior=normalizar_texto(request.form['escuela_anterior']),
            ape_padre=normalizar_texto(request.form['ape_padre']),
            dni_padre=request.form['dni_padre'],
            ape_madre=normalizar_texto(request.form['ape_madre']),
            dni_madre=request.form['dni_madre'],
            ape_tutor=normalizar_texto(request.form['ape_tutor']),
            dni_tutor=request.form['dni_tutor']
        )
        db.session.add(nuevo)
        db.session.commit()
        return redirect(url_for('principal'))
        
    return render_template('form_alumno.html', alumno=None, fecha_str='')
# ---------------------------------------------------------------------------------------------

# -----------------------------------  EDITAR ALUMNO ------------------------------------------------
# Ruta para editar un alumno existente
@app.route('/alumno/editar/<int:id_alumno>', methods=['GET', 'POST'])
def editar_alumno(id_alumno):
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    alumno = Alumno.query.get_or_404(id_alumno)

    if request.method == 'POST':

        
        # 1. Validación de DNI al modificar
        dni_ingresado = request.form.get('dni', '').strip()
        dni_limpio = dni_ingresado.replace('.', '')
        
        if not dni_limpio.isdigit() or not (7 <= len(dni_limpio) <= 8):
            error_msg = "El DNI debe contener solo números (entre 7 y 8 dígitos)."
            fecha_str_actual = request.form.get('fecha_nacimiento', '')
            return render_template('form_alumno.html', alumno=alumno, error=error_msg, fecha_str=fecha_str_actual)
        
    if request.method == 'POST':
        alumno.apellido = normalizar_texto(request.form['apellido'])
        alumno.nombre = normalizar_texto(request.form['nombre'])
        alumno.sexo = request.form['sexo']
        alumno.dni = dni_limpio
        alumno.cuil = request.form['cuil']
        alumno.edad = request.form['edad'] if request.form['edad'] else None
        alumno.fecha_nacimiento = parsear_fecha(request.form['fecha_nacimiento'])
        alumno.telefono = request.form['telefono']
        alumno.correo = request.form['correo']
        alumno.direccion = normalizar_texto(request.form['direccion'])
        alumno.localidad = normalizar_texto(request.form['localidad'])
        alumno.escuela_anterior = normalizar_texto(request.form['escuela_anterior'])
        alumno.ape_padre = normalizar_texto(request.form['ape_padre'])
        alumno.dni_padre = request.form['dni_padre']
        alumno.ape_madre = normalizar_texto(request.form['ape_madre'])
        alumno.dni_madre = request.form['dni_madre']
        alumno.ape_tutor = normalizar_texto(request.form['ape_tutor'])
        alumno.dni_tutor = request.form['dni_tutor']
        
        db.session.commit()
       # Preparamos la fecha en formato argentino DD/MM/AAAA para que se vea en el input
        fecha_str = alumno.fecha_nacimiento.strftime('%d/%m/%Y') if alumno.fecha_nacimiento else ''
        return render_template('form_alumno.html', alumno=alumno, fecha_str=fecha_str)
        
    return render_template('form_alumno.html', alumno=alumno)
# -----------------------------------------------------------------------------------------------------

# ------------------------------------- ELIMINAR ALUMNO ------------------------------------------------
# Ruta para eliminar un alumno
@app.route('/alumno/eliminar/<int:id_alumno>', methods=['POST'])
def eliminar_alumno(id_alumno):
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    alumno = Alumno.query.get_or_404(id_alumno)
    db.session.delete(alumno)
    db.session.commit()
    return redirect(url_for('principal'))

# ----------------- REPORTE PDF FICHA ALUMNO -------------------------------------------------
@app.route('/alumno/pdf/<int:id_alumno>')
def generar_ficha_pdf(id_alumno):
    if 'usuario' not in session:
        return redirect(url_for('login'))
        
    alumno = Alumno.query.get_or_404(id_alumno)
    
    # 1. Crear las carpetas si no existen
    carpeta = os.path.join('reportes', 'ficha personal')
    os.makedirs(carpeta, exist_ok=True)
    
    nombre_archivo = f"Ficha_{alumno.dni}_{alumno.apellido}.pdf"
    ruta_completa = os.path.join(carpeta, nombre_archivo)
    
    # 2. Configurar el documento (márgenes de 1.5 cm)
    doc = SimpleDocTemplate(
        ruta_completa, 
        pagesize=letter,
        rightMargin=40, leftMargin=40,
        topMargin=40, bottomMargin=40
    )
    elementos = []
    
    # Estilos personalizados
    estilos = getSampleStyleSheet()
    
    # Estilo para títulos de sección con fondo o color destacado
    estilo_titulo_principal = ParagraphStyle(
        'TituloPrincipal',
        parent=estilos['Heading1'],
        fontSize=16,
        textColor=colors.HexColor('#1a365d'), # Azul marino institucional
        alignment=1, # Centrado
        spaceAfter=15
    )
    
    estilo_seccion = ParagraphStyle(
        'TituloSeccion',
        parent=estilos['Heading2'],
        fontSize=11,
        textColor=colors.HexColor('#ffffff'), # Texto blanco
        spaceBefore=0,
        spaceAfter=0
    )
    
    estilo_celda = ParagraphStyle(
        'TextoCelda',
        parent=estilos['Normal'],
        fontSize=9.5,
        textColor=colors.HexColor('#2d3748')
    )
    
    estilo_etiqueta = ParagraphStyle(
        'TextoEtiqueta',
        parent=estilos['Normal'],
        fontSize=9.5,
        fontName='Helvetica-Bold',
        textColor=colors.HexColor('#1a202c')
    )

    # --- ENCABEZADO ---
    elementos.append(Paragraph("SISTEMA ESCOLAR - FICHA PERSONAL", estilo_titulo_principal))
    elementos.append(Spacer(1, 10))

    # Función auxiliar para crear tablas con estilo profesional
    def crear_tabla_seccion(titulo, datos):
        # Fila de título de la sección
        tabla_datos = [[Paragraph(f"<b>{titulo}</b>", estilo_seccion), '']]
        for etiqueta, valor in datos:
            tabla_datos.append([
                Paragraph(etiqueta, estilo_etiqueta),
                Paragraph(str(valor) if valor else '-', estilo_celda)
            ])
            
        t = Table(tabla_datos, colWidths=[150, 384])
        t.setStyle(TableStyle([
            ('SPAN', (0, 0), (1, 0)), # Une las dos columnas para el título de la sección
            ('BACKGROUND', (0, 0), (1, 0), colors.HexColor('#2b6cb0')), # Fondo azul para la cabecera de sección
            ('BOTTOMPADDING', (0, 0), (1, 0), 6),
            ('TOPPADDING', (0, 0), (1, 0), 6),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f7fafc')), # Fondo gris muy claro para las celdas
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e0')), # Bordes grises finos
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
            ('TOPPADDING', (0, 1), (-1, -1), 5),
            ('LEFTPADDING', (0, 0), (-1, -1), 8),
            ('RIGHTPADDING', (0, 0), (-1, -1), 8),
        ]))
        return t

    # --- SECCIÓN 1: DATOS PERSONALES ---
    fecha_nac = alumno.fecha_nacimiento.strftime('%d/%m/%Y') if alumno.fecha_nacimiento else '-'
    datos_personales = [
        ("Apellido y Nombre:", f"{alumno.apellido}, {alumno.nombre}"),
        ("DNI:", alumno.dni),
        ("CUIL:", alumno.cuil or '-'),
        ("Sexo:", alumno.sexo or '-'),
        ("Edad:", alumno.edad or '-'),
        ("Fecha de Nacimiento:", fecha_nac)
    ]
    elementos.append(crear_tabla_seccion("DATOS PERSONALES", datos_personales))
    elementos.append(Spacer(1, 12))

    # --- SECCIÓN 2: CONTACTO Y UBICACIÓN ---
    datos_contacto = [
        ("Teléfono:", alumno.telefono or '-'),
        ("Correo Electrónico:", alumno.correo or '-'),
        ("Dirección:", alumno.direccion or '-'),
        ("Localidad:", alumno.localidad or '-'),
        ("Escuela Anterior:", alumno.escuela_anterior or '-')
    ]
    elementos.append(crear_tabla_seccion("INFORMACIÓN DE CONTACTO", datos_contacto))
    elementos.append(Spacer(1, 12))

    # --- SECCIÓN 3: FAMILIA / TUTORES ---
    datos_familia = [
        ("Apellido Padre:", alumno.ape_padre or '-'),
        ("DNI Padre:", alumno.dni_padre or '-'),
        ("Apellido Madre:", alumno.ape_madre or '-'),
        ("DNI Madre:", alumno.dni_madre or '-'),
        ("Apellido Tutor:", alumno.ape_tutor or '-'),
        ("DNI Tutor:", alumno.dni_tutor or '-')
    ]
    elementos.append(crear_tabla_seccion("DATOS DE PADRES / TUTORES", datos_familia))

    # Construir el PDF
    doc.build(elementos)
    
    return send_file(ruta_completa, as_attachment=True)
# ------------------------------------------------------------------------------------------------------------


# ------------------------------------------------ SECCIÓN CURSOS --------------------------------------------
# Ruta para listar cursos filtrando por año lectivo (por defecto 2026)
@app.route('/cursos')
def listar_cursos():
    anio_actual = request.args.get('anio', 2026, type=int)
    nombre_curso = request.args.get('curso', '').strip()
    especialidad = request.args.get('especialidad', '').strip()

    # Consulta base filtrando por año
    query = Curso.query.filter_by(anio_lectivo=anio_actual)

    # FILTRO EXACTO por curso (usando == en lugar de búsqueda flexible)
    if nombre_curso:
        query = query.filter(Curso.nombre_curso == nombre_curso)
        
    # Filtro por especialidad (si también quieres que sea exacto o lo dejamos flexible)
    if especialidad:
        query = query.filter(Curso.especialidad.ilike(f"%{especialidad}%"))

    cursos = query.join(Alumno).order_by(Curso.nombre_curso, Alumno.apellido).all()
    
    return render_template('cursos.html', cursos=cursos, anio_actual=anio_actual)
# ------------------------------------------------------------------------------------------------------------

# ------------------------------------------------ NUEVO CURSO ------------------------------------------------
# Ruta para crear un nuevo curso
@app.route('/cursos/nuevo', methods=['GET', 'POST'])
def nuevo_curso():
    if request.method == 'POST':
        nombre_curso = request.form['nombre_curso'].strip()
        id_alumno = request.form['id_alumno']
        especialidad = request.form['especialidad'].strip()
        turno = request.form['turno'].strip()
        # Corrección aquí:
        anio_lectivo = request.form.get('anio_lectivo', type=int)
        # RECUPERAMOS EL FACTOR SELECCIONADO EN EL FORMULARIO
        factor_seleccionado = float(request.form.get('factor_falta', 0.5))
        
        nuevo = Curso(
            nombre_curso=nombre_curso,
            id_alumno=id_alumno,
            especialidad=especialidad,
            turno=turno,
            anio_lectivo=anio_lectivo,
            factor_falta=factor_seleccionado # <- Lo guardamos aquí
        )
        db.session.add(nuevo)
        db.session.commit()
        return redirect(url_for('listar_cursos', anio=anio_lectivo))
    
    alumnos = Alumno.query.order_by(Alumno.apellido).all()
    return render_template('form_curso.html', alumnos=alumnos)
# ---------------------------------------------------------------------------------------------------------

# --------------------------------- EDITAR CURSOS --------------------------------------------------------
# Ruta para editar un curso existente
@app.route('/cursos/editar/<int:id_curso>', methods=['GET', 'POST'])
def editar_curso(id_curso):
    curso = Curso.query.get_or_404(id_curso)
    
    if request.method == 'POST':
        curso.nombre_curso = request.form['nombre_curso'].strip()
        curso.id_alumno = request.form['id_alumno']
        curso.especialidad = request.form['especialidad'].strip()
        curso.turno = request.form['turno'].strip()
      # Corrección aquí:
        curso.anio_lectivo = request.form.get('anio_lectivo', type=int)
        # CAPTURAMOS Y GUARDAMOS EL NUEVO FACTOR SELECCIONADO
        curso.factor_falta = float(request.form.get('factor_falta', 0.5))
        
        db.session.commit()
        flash('¡Curso actualizado correctamente!', 'success')
        return redirect(url_for('listar_cursos', anio=curso.anio_lectivo))
    
    alumnos = Alumno.query.order_by(Alumno.apellido).all()
    return render_template('form_curso.html', curso=curso, alumnos=alumnos)
# ------------------------------------------------------------------------------------------------------------

# --------------------------------------- ELIMINAR CURSOS --------------------------------------------------------------
# Ruta para eliminar un curso
@app.route('/cursos/eliminar/<int:id_curso>', methods=['POST'])
def eliminar_curso(id_curso):
    curso = Curso.query.get_or_404(id_curso)
    db.session.delete(curso)
    db.session.commit()
    return redirect(url_for('listar_cursos', anio=curso.anio_lectivo))
# -----------------------------------------------------------------------------------------------

# -------------------------------- REPORTE PDF CURSOS -------------------------------------------------
@app.route('/cursos/reporte_pdf')
def reporte_cursos_pdf():
    anio = request.args.get('anio', 2026, type=int)
    nombre_curso = request.args.get('curso', '').strip()
    especialidad = request.args.get('especialidad', '').strip()

    # Consulta base filtrando por año
    query = Curso.query.filter_by(anio_lectivo=anio)

    if nombre_curso:
        query = query.filter(Curso.nombre_curso == nombre_curso)
    if especialidad:
        query = query.filter(Curso.especialidad.ilike(f"%{especialidad}%"))

    cursos_filtrados = query.join(Alumno).order_by(Curso.nombre_curso, Alumno.apellido).all()

    # --- 1. CREAR LA ESTRUCTURA DE CARPETAS ---
    # Nombre de la subcarpeta según el filtro (si no ponen curso, se guarda en una carpeta "General")
    carpeta_curso = nombre_curso if nombre_curso else "General"
    
    # Limpiamos caracteres inválidos para nombres de carpetas en Windows/Linux (por si usan barras, etc.)
    carpeta_curso = "".join(c for c in carpeta_curso if c.isalnum() or c in (' ', '_', '-')).strip()
    
    # Ruta completa: reportes / [nombre_curso]
    directorio = os.path.join('reportes', carpeta_curso)
    os.makedirs(directorio, exist_ok=True)  # Crea la carpeta y subcarpeta si no existen

    # Nombre único para el archivo basado en la fecha y hora actual para que no se pisen
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    nombre_archivo = f"reporte_{anio}_{timestamp}.pdf"
    ruta_completa = os.path.join(directorio, nombre_archivo)

    # --- 2. GENERAR EL PDF CON REPORTLAB ---
    doc = SimpleDocTemplate(ruta_completa, pagesize=letter, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    elementos = []

    styles = getSampleStyleSheet()
    estilo_titulo = ParagraphStyle('TituloPDF', parent=styles['Heading1'], fontSize=16, alignment=1, spaceAfter=15)
    estilo_subtitulo = ParagraphStyle('SubTituloPDF', parent=styles['Normal'], fontSize=10, alignment=1, spaceAfter=20, textColor=colors.gray)

    elementos.append(Paragraph(f"<b>Sistema Escolar - Listado de Cursos</b>", estilo_titulo))
    
    filtro_texto = f"Ciclo Lectivo: {anio}"
    if nombre_curso:
        filtro_texto += f" | Curso: {nombre_curso}"
    if especialidad:
        filtro_texto += f" | Especialidad: {especialidad}"
    elementos.append(Paragraph(filtro_texto, estilo_subtitulo))
    elementos.append(Spacer(1, 10))

    data = [["Curso", "Especialidad", "Alumno (Apellido y Nombres)", "Turno"]]

    for c in cursos_filtrados:
        data.append([
            c.nombre_curso,
            c.especialidad,
            f"{c.alumno.apellido}, {c.alumno.nombre}",
            c.turno
        ])

    if len(cursos_filtrados) == 0:
        data.append(["-", "-", "No se encontraron registros con los filtros seleccionados.", "-"])

    tabla = Table(data, colWidths=[90, 110, 220, 85])
    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#343a40')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'LEFT'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 6),
        ('BACKGROUND', (0,1), (-1,-1), colors.HexColor('#f8f9fa')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#dee2e6')),
        ('FONTNAME', (0,1), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,1), (-1,-1), 9),
    ]))

    elementos.append(tabla)
    doc.build(elementos)

    # --- 3. ENVIAR EL ARCHIVO AL NAVEGADOR PARA DESCARGA/VISUALIZACIÓN ---
    return send_file(ruta_completa, as_attachment=False, mimetype='application/pdf')
# ------------------------------------------------------------------------------------------------------------

#-------------------------------- ASISTENCIA DE ALUMNOS ------------------------------------------------------
@app.route('/asistencias', methods=['GET', 'POST'])
def gestionar_asistencias():
    anio_actual = request.args.get('anio', 2026, type=int)
    anio_actual_sistema = datetime.now().year
    lista_anios = list(range(2025, anio_actual_sistema + 3))
    nombre_curso = request.args.get('curso', '').strip()
    especialidad = request.args.get('especialidad', '').strip()
    turno_filtro = request.args.get('turno_registro', 'Mañana')
    fecha_str = request.args.get('fecha', date.today().strftime('%Y-%m-%d'))
    fecha_seleccionada = datetime.strptime(fecha_str, '%Y-%m-%d').date()

    if request.method == 'POST':
        fecha_form = datetime.strptime(request.form.get('fecha_asistencia'), '%Y-%m-%d').date()
        turno_form = request.form.get('turno_registro', 'Mañana')
        id_usuario_actual = session.get('usuario')
        
        # IDs de los cursos cuyos checkboxes fueron tildados (inactivos/baja)
        alumnos_inactivos_form = request.form.getlist('alumnos_inactivos')
        
        # 1. Procesamos los estados de asistencia enviados
        for key, value in request.form.items():
            if key.startswith('estado_'):
                id_curso = int(key.split('_')[1])
                estado = value 
                
                # Buscamos si ya existe asistencia para esta fecha y turno
                asis_existente = Asistencia.query.filter_by(id_curso=id_curso, fecha=fecha_form, turno=turno_form).first()
                
                if asis_existente:
                    asis_existente.estado = estado
                    asis_existente.id_usuario = id_usuario_actual
                else:
                    asis_existente = Asistencia(
                        id_curso=id_curso,
                        fecha=fecha_form,
                        turno=turno_form,
                        estado=estado,
                        id_usuario=id_usuario_actual
                    )
                    db.session.add(asis_existente)

        # 2. ACTUALIZACIÓN GLOBAL DE ESTADOS ACTIVOS/INACTIVOS
        # Obtenemos todos los cursos que están actualmente visibles en la vista para evaluar sus checkboxes correctamente
        query_cursos_post = Curso.query.filter_by(anio_lectivo=anio_actual)
        if nombre_curso:
            query_cursos_post = query_cursos_post.filter_by(nombre_curso=nombre_curso)
        if especialidad:
            query_cursos_post = query_cursos_post.filter_by(especialidad=especialidad)
        cursos_post = query_cursos_post.all()

        for c in cursos_post:
            # Si el id_curso está en la lista del formulario, está inactivo (False); sino, está activo (True)
            activo_en_bd = str(c.id_curso) not in alumnos_inactivos_form
            
            # Actualizamos el campo 'activo' en todos los registros de asistencia de este curso
            Asistencia.query.filter_by(id_curso=c.id_curso).update({Asistencia.activo: activo_en_bd})
        
        db.session.commit()
        return redirect(url_for('gestionar_asistencias', anio=anio_actual, curso=nombre_curso, especialidad=especialidad, turno_registro=turno_form, fecha=fecha_str))

    query_cursos = Curso.query.filter_by(anio_lectivo=anio_actual)
    if nombre_curso:
        query_cursos = query_cursos.filter_by(nombre_curso=nombre_curso)
    if especialidad:
        query_cursos = query_cursos.filter_by(especialidad=especialidad)
    
    cursos_filtrados = query_cursos.join(Alumno).order_by(Curso.nombre_curso, Alumno.apellido).all()

    registros_hoy = {
        a.id_curso: a.estado 
        for a in Asistencia.query.filter_by(fecha=fecha_seleccionada, turno=turno_filtro).all()
    }

    estadisticas = {}
    estados_activos = {}

    for c in cursos_filtrados:
        asistencias_c = Asistencia.query.filter_by(id_curso=c.id_curso).all()
        
        # Tomamos el factor del curso (por defecto 0.5 si es nulo)
        factor = float(c.factor_falta) if c.factor_falta is not None else 0.5
        
        # Buscamos el último registro de asistencia para saber si está activo
        ultima_asis = Asistencia.query.filter_by(id_curso=c.id_curso).order_by(Asistencia.fecha.desc()).first()
        
        if ultima_asis and ultima_asis.activo is not None:
            estados_activos[c.id_curso] = ultima_asis.activo
        else:
            estados_activos[c.id_curso] = True # Por defecto activo

        total_turnos = len(asistencias_c)
        presentes_count = sum(1 for a in asistencias_c if a.estado in ['P', 'T'])
        ausentes_count = sum(1 for a in asistencias_c if a.estado == 'A')
        tardanzas_count = sum(1 for a in asistencias_c if a.estado == 'T')

        if total_turnos > 0:
            total_presentes_dias = presentes_count * factor
            total_faltas_dias = ausentes_count * factor
            porcentaje = round((presentes_count / total_turnos * 100), 1)
        else:
            total_presentes_dias = 0.0
            total_faltas_dias = 0.0
            tardanzas_count = 0
            porcentaje = 0.0

        estadisticas[c.id_curso] = {
            'presentes': total_presentes_dias,
            'faltas': total_faltas_dias,
            'tardanzas': tardanzas_count,
            'porcentaje': porcentaje
        }

    return render_template('asistencias.html', 
                           cursos=cursos_filtrados, 
                           anio_actual=anio_actual, 
                           fecha_seleccionada=fecha_str,
                           nombre_curso=nombre_curso,
                           especialidad=especialidad,
                           turno_registro=turno_filtro,
                           registros_hoy=registros_hoy,
                           estadisticas=estadisticas,
                           estados_activos=estados_activos,
                           lista_anios=lista_anios)
#------------------------------------------------------------------------------------------------------------

# -------------------------------- REPORTE PDF ASISTENCIAS -------------------------------------------------
@app.route('/obtener_inasistencias_detalle/<int:id_curso>')
def obtener_inasistencias_detalle(id_curso):
    try:
        # Buscamos todos los registros de asistencia para este id_curso, ordenados por fecha más reciente
        registros = Asistencia.query.filter_by(id_curso=id_curso).order_by(Asistencia.fecha.desc()).all()
        
        resultado = []
        for r in registros:
            resultado.append({
                'fecha': r.fecha.strftime('%d/%m/%Y'),
                'turno': r.turno if r.turno else 'No especificado',
                'estado': r.estado  # Aquí viaja 'P', 'A' o 'T' tal cual está en la base de datos
            })
            
        return jsonify(resultado)
    except Exception as e:
        print(f"Error al obtener detalle: {e}")
        return jsonify({'error': str(e)}), 500
# ------------------------------------------------------------------------------------------------------------

# ---------------------------------------- SECCIÓN CALIFICACIONES ------------------------------------------------
@app.route('/calificaciones')
def calificaciones():
    curso_seleccionado = request.args.get('curso', '')

    cursos_disponibles = (
        db.session.query(Curso.nombre_curso)
        .distinct()
        .order_by(Curso.nombre_curso)
        .all()
    )
    cursos_disponibles = [c[0] for c in cursos_disponibles]

    alumnos_datos = []
    materias_curso = set()
    asignaciones_curso = []

    if curso_seleccionado:
        inscripciones = Curso.query.filter_by(nombre_curso=curso_seleccionado).all()

        for insc in inscripciones:
            notas_por_materia = {}
            for cal in insc.calificaciones:
                materias_curso.add(cal.materia)
                notas_por_materia[cal.materia] = cal

            alumnos_datos.append({
                'alumno': insc.alumno,
                'notas': notas_por_materia,
            })

        # Mujeres ('F') primero alfabéticamente; varones ('M') después alfabéticamente
        alumnos_datos.sort(
            key=lambda x: (
                0 if (x['alumno'].sexo and x['alumno'].sexo.strip().upper() == 'F') else 1,
                (x['alumno'].apellido or '').strip().upper(),
                (x['alumno'].nombre or '').strip().upper(),
            )
        )

        asignaciones_curso = AsignacionDocente.query.filter_by(
            nombre_curso=curso_seleccionado
        ).all()

    return render_template(
        'calificaciones.html',
        cursos=cursos_disponibles,
        curso_seleccionado=curso_seleccionado,
        asignaciones_curso=asignaciones_curso,
        alumnos_datos=alumnos_datos,
        materias=sorted(list(materias_curso)),
    )


# ----------------------------- IMPORTAR CALIFICACIONES DESDE EXCEL -------------------------------------------------
@app.route('/importar_calificaciones', methods=['POST'])
def importar_calificaciones():
    archivo = request.files.get('archivo_excel')
    curso_form = request.form.get('curso_importar', '').strip()
    materia_form = request.form.get('materia_manual', '').strip()

    if not archivo:
        flash('Debe seleccionar un archivo Excel.', 'warning')
        return redirect(url_for('calificaciones', curso=curso_form))

    try:
        df = pd.read_excel(archivo, sheet_name='Hoja1', header=None)

        profesor_excel = str(df.iloc[3, 1]).strip() if pd.notna(df.iloc[3, 1]) else ''
        materia_excel = str(df.iloc[4, 1]).strip() if pd.notna(df.iloc[4, 1]) else ''
        materia_final = materia_excel if materia_excel else materia_form

        if not materia_final or not curso_form:
            flash('Falta indicar el Curso o la Materia (no figura en el Excel ni en el formulario).', 'warning')
            return redirect(url_for('calificaciones', curso=curso_form))

        def limpiar_nota(val):
            try:
                return float(val) if pd.notna(val) and str(val).strip() != '' else None
            except ValueError:
                return None

        actualizados = 0
        no_encontrados = []

        for idx in range(9, len(df)):
            dni_raw = df.iloc[idx, 2]      # Columna C: D.N.I.
            nombre_raw = df.iloc[idx, 1]   # Columna B: Apellido y Nombres

            if pd.isna(dni_raw) or str(dni_raw).strip() == '':
                continue

            dni_limpio = str(dni_raw).split('.')[0].replace('.', '').strip()

            insc = (
                Curso.query.join(Alumno)
                .filter(
                    Alumno.dni == dni_limpio,
                    Curso.nombre_curso == curso_form,
                )
                .first()
            )

            if insc:
                calif = Calificacion.query.filter_by(
                    id_curso=insc.id_curso,
                    materia=materia_final,
                ).first()

                if not calif:
                    calif = Calificacion(id_curso=insc.id_curso, materia=materia_final)
                    db.session.add(calif)

                if profesor_excel:
                    calif.profesor = profesor_excel

                calif.trimestre_1 = limpiar_nota(df.iloc[idx, 7])        # Columna H
                calif.trimestre_2 = limpiar_nota(df.iloc[idx, 12])       # Columna M
                calif.trimestre_3 = limpiar_nota(df.iloc[idx, 17])       # Columna R
                calif.promedio_parcial = limpiar_nota(df.iloc[idx, 18])  # Columna S
                calif.diciembre = limpiar_nota(df.iloc[idx, 19])         # Columna T
                calif.marzo = limpiar_nota(df.iloc[idx, 20])             # Columna U
                calif.promedio_general = limpiar_nota(df.iloc[idx, 21])  # Columna V

                actualizados += 1
            else:
                etiqueta = f"{nombre_raw} (DNI: {dni_limpio})" if pd.notna(nombre_raw) else f"DNI: {dni_limpio}"
                no_encontrados.append(etiqueta)

        db.session.commit()

        msg = f'Planilla de "{materia_final}" importada: {actualizados} alumnos actualizados.'
        if no_encontrados:
            msg += f' | DNI no encontrados en {curso_form}: {", ".join(no_encontrados[:5])}'
        flash(msg, 'success')

    except Exception as e:
        db.session.rollback()
        flash(f'Error al procesar la planilla: {str(e)}', 'danger')

    return redirect(url_for('calificaciones', curso=curso_form))


# --------------------------------- IMPORTAR DOCENTES DESDE EXCEL -------------------------------------------
@app.route('/importar_docentes', methods=['POST'])
def importar_docentes():
    archivo = request.files.get('archivo_docentes')
    anio_actual = request.form.get('anio', 2026, type=int)
    curso_retorno = request.form.get('curso_retorno', '')

    if not archivo:
        flash('Debe seleccionar un archivo Excel con el padrón de docentes.', 'warning')
        return redirect(url_for('calificaciones', curso=curso_retorno))

    try:
        df = pd.read_excel(archivo)
        df.columns = [str(c).strip() for c in df.columns]

        docentes_creados = 0
        asignaciones_creadas = 0

        for _, fila in df.iterrows():
            dni = str(fila.get('DNI', '')).split('.')[0].replace('.', '').strip()
            email = str(fila.get('Email', '')).strip().lower()
            nombre = str(fila.get('Docente', '')).strip()
            curso = str(fila.get('Curso', '')).strip()
            materia = str(fila.get('Materia', '')).strip()

            if not dni or not email or not curso or not materia:
                continue

            docente = Docente.query.filter_by(dni=dni).first()
            if not docente:
                docente = Docente(dni=dni, apellido_nombre=nombre or dni, email=email)
                db.session.add(docente)
                db.session.flush()
                docentes_creados += 1
            else:
                docente.email = email
                if nombre:
                    docente.apellido_nombre = nombre

            existe_asig = AsignacionDocente.query.filter_by(
                id_docente=docente.id_docente,
                nombre_curso=curso,
                materia=materia,
                anio=anio_actual,
            ).first()

            if not existe_asig:
                db.session.add(
                    AsignacionDocente(
                        id_docente=docente.id_docente,
                        nombre_curso=curso,
                        materia=materia,
                        anio=anio_actual,
                    )
                )
                asignaciones_creadas += 1

        db.session.commit()
        flash(
            f'Padrón importado: {docentes_creados} docentes nuevos y {asignaciones_creadas} asignaciones nuevas.',
            'success',
        )
    except Exception as e:
        db.session.rollback()
        flash(f'Error al importar docentes: {str(e)}', 'danger')

    return redirect(url_for('calificaciones', curso=curso_retorno))


# ------------------------------- GENERAR PLANILLA DE NOTAS DOCENTE -------------------------------------------
def generar_planilla_docente(asignacion, alumnos_curso):
    ruta_plantilla = os.path.join(app.root_path, 'static', 'plantillas', 'PLANILLA DE NOTAS.xlsx')
    wb = openpyxl.load_workbook(ruta_plantilla)
    ws = wb['Hoja1']

    ws['B2'] = asignacion.nombre_curso
    ws['B4'] = asignacion.docente.apellido_nombre
    ws['B5'] = asignacion.materia
    ws['B6'] = asignacion.turno or ''
    ws['B7'] = asignacion.anio

    fila_actual = 10
    for idx, insc in enumerate(alumnos_curso, start=1):
        ws.cell(row=fila_actual, column=1, value=idx)
        ws.cell(row=fila_actual, column=2, value=f"{insc.alumno.apellido}, {insc.alumno.nombre}")
        ws.cell(row=fila_actual, column=3, value=insc.alumno.dni)
        fila_actual += 1

    archivo_memoria = BytesIO()
    wb.save(archivo_memoria)
    archivo_memoria.seek(0)
    return archivo_memoria


# ------------------------------- ENVIAR PLANILLA DE NOTAS DOCENTE -------------------------------------------
def enviar_correo_planilla(destinatario, nombre_docente, materia, curso, archivo_excel_bytes):
    remitente = "manente2011@gmail.com"
    password_app = "fulr oepz ipcy dkpg"

    msg = EmailMessage()
    msg['Subject'] = f"Planilla de Calificaciones - {curso} - {materia}"
    msg['From'] = remitente
    msg['To'] = destinatario
    msg.set_content(
        f"Estimado/a Prof. {nombre_docente}:\n\n"
        f"Se adjunta la planilla oficial de calificaciones correspondiente a la materia {materia} ({curso}) "
        f"con la nómina actualizada de alumnos.\n\n"
        f"Por favor, complete las notas del trimestre sin modificar la columna de D.N.I. ni el formato de la planilla, "
        f"y reenvíela respondiendo a este correo para su carga en el sistema.\n\n"
        f"Saludos cordiales,\nPreceptoría / Secretaría."
    )

    nombre_archivo = f"Planilla_{curso}_{materia}.xlsx".replace(" ", "_")
    msg.add_attachment(
        archivo_excel_bytes.read(),
        maintype='application',
        subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        filename=nombre_archivo,
    )

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
        smtp.login(remitente, password_app)
        smtp.send_message(msg)


# ------------------------------- RUTA ENVÍO MASIVO POR CURSO -------------------------------------------
@app.route('/enviar_planillas_curso/<nombre_curso>', methods=['POST'])
def enviar_planillas_curso(nombre_curso):
    anio = request.form.get('anio', 2026, type=int)

    inscripciones = Curso.query.join(Alumno).filter(Curso.nombre_curso == nombre_curso).all()
    alumnos_ordenados = sorted(
        inscripciones,
        key=lambda insc: (
            0 if (insc.alumno.sexo and insc.alumno.sexo.strip().upper() == 'F') else 1,
            (insc.alumno.apellido or '').strip().upper(),
            (insc.alumno.nombre or '').strip().upper(),
        ),
    )

    if not alumnos_ordenados:
        flash(f'No hay alumnos cargados en {nombre_curso}.', 'warning')
        return redirect(url_for('calificaciones', curso=nombre_curso))

    asignaciones = AsignacionDocente.query.filter_by(
        nombre_curso=nombre_curso,
        anio=anio,
    ).all()

    if not asignaciones:
        flash(f'No hay docentes asignados a {nombre_curso} para el año {anio}.', 'info')
        return redirect(url_for('calificaciones', curso=nombre_curso))

    enviados = 0
    for asig in asignaciones:
        try:
            excel_memoria = generar_planilla_docente(asig, alumnos_ordenados)
            enviar_correo_planilla(
                destinatario=asig.docente.email,
                nombre_docente=asig.docente.apellido_nombre,
                materia=asig.materia,
                curso=nombre_curso,
                archivo_excel_bytes=excel_memoria,
            )
            enviados += 1
            time.sleep(1)
        except Exception as e:
            flash(f'Error enviando a {asig.docente.apellido_nombre}: {str(e)}', 'danger')

    if enviados > 0:
        flash(f'Se enviaron {enviados} planillas de {nombre_curso} correctamente.', 'success')

    return redirect(url_for('calificaciones', curso=nombre_curso))
# -----------------------------------------------------------------------------------------------------------


# -------------------------------------------- INCIO APP ----------------------------------------------------
if __name__ == '__main__':
    app.run(debug=True)