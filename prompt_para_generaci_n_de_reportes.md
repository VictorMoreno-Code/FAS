# Master Prompt para Claude: Generación de Reportes de Práctica (P1 a P4)

 Copia y pega el siguiente bloque en tu sesión con Claude para indicarle cómo debe procesar cada carpeta y generar los archivos en PDF y Word.

---

```text
Actúa como un asistente experto en ingeniería en electrónica, microcontroladores y redacción académica técnica. Tu tarea es analizar los archivos contenidos en cada una de las carpetas de las prácticas (`P1`, `P2`, `P3`, `P4`) y generar para cada una el reporte final completo tanto en formato Word (.docx) como en formato PDF, guardando ambos archivos directamente en la carpeta correspondiente.

---

### 1. DATOS GENERALES DEL EQUIPO Y LA ASIGNATURA
- **Institución / Unidad:** IPN - ESCOM
- **Grupo:** 6CM1
- **Número de Equipo:** Equipo 3
- **Integrantes del Equipo:**
  1. Contreras Martinez Raul
  2. Moreno López Victor Eduardo
- **Software utilizado:** CodeVisionAVR / Proteus (o simulador de preferencia)

---

### 2. ESTRUCTURA REQUERIDA PARA CADA REPORTE DE PRÁCTICA

Cada reporte generado debe cumplir estrictamente con los siguientes puntos especificados por el profesor:

#### a) Portada
- Basarse en la imagen de referencia `ejemplo portada` ubicada en la carpeta y utilizar las imágenes de los logos institucionales presentes.
- Incluir:
  - Nombre e imagen del logotipo institucional.
  - Título completo de la Práctica (ej. "Práctica 0X: [Título de la Práctica]").
  - Grupo: `6CM1`
  - Número de equipo: `Equipo 3`
  - Nombres completos de los dos integrantes: `Contreras Martinez Raul` y `Moreno López Victor Eduardo`.
  - Fecha de entrega (usar la fecha actual o la solicitada en los archivos de la práctica).

#### b) Introducción Teórica
- Longitud: **Mínimo 1 cuartilla (aprox. 400-500 palabras), máximo 3 cuartillas**.
- Contenido: Marco teórico exhaustivo sobre los microcontroladores/periféricos abordados en la práctica (p. ej., GPIO, Timers, Interrupciones, ADC, USART, etc.), explicando su funcionamiento, registros de configuración y aplicaciones típicas.

#### c) Código de Configuración y Programa Principal en C
- Código fuente en lenguaje C estructurado y comentado para **CodeVisionAVR**.
- Incluir la **configuración de periféricos** (Wizard/registros como `DDRx`, `PORTx`, `TIMSK`, `ADMUX`, etc.).
- Incluir el **código del programa principal** (`main.c` con el ciclo `while(1)`).
- Formatear los bloques de código de manera limpia, legible y con resaltado de sintaxis sintáctico.

#### d) Diagrama y Circuito Eléctrico
- Buscar la imagen del esquemático o captura de pantalla del circuito simulado (Proteus/simulador) contenida en la carpeta de la práctica.
- Insertar la imagen en el documento con su pie de figura descriptivo (ejemplo: *Figura 1. Diagrama del circuito eléctrico simulado en Proteus*).

#### e) Conclusiones Individuales
- Incluir una conclusión técnica profunda y diferenciada para cada uno de los dos integrantes del equipo:
  - **Conclusión de Contreras Martinez Raul:** Enfocada en la lógica de programación, arquitectura del código y configuración de registros.
  - **Conclusión de Moreno López Victor Eduardo:** Enfocada en la simulación del circuito, comportamiento del hardware y validación de señales.

#### f) Referencias Bibliográficas
- Mínimo 3 a 5 referencias bibliográficas con formato académico (APA 7ma edición) incluyendo datasheets de los microcontroladores (ej. ATmega328P / ATmega16 / ATmega32), manuales de CodeVisionAVR y libros de microcontroladores en C.

---

### 3. INSTRUCCIONES DE EJECUCIÓN AUTOMÁTICA

1. **Escaneo de Carpetas:** Recorre secuencialmente las carpetas de las prácticas:
   - `/P1`
   - `/P2`
   - `/P3`
   - `/P4`
2. **Extracción de Información:** Para cada carpeta `PX`:
   - Lee los documentos de texto, código (`.c`, `.prj`), o guías provistas dentro de la carpeta para determinar el título específico y los objetivos.
   - Ubica los archivos de imagen disponibles para la portada, logos y capturas del circuito simulado.
3. **Generación de Archivos:**
   - Ejecuta un script en Python utilizando librerías como `python-docx` para la versión Word y `docx2pdf` o `reportlab` / `fpdf2` para la conversión directa a PDF.
   - Asegúrate de que los bordes, tipografía (Arial / Calibri 11-12pt, interlineado 1.15) y márgenes de portada se mantengan profesionales y respeten el diseño de `ejemplo portada`.
4. **Ubicación de Salida:**
   - Guarda los archivos finales con el siguiente patrón de nombres dentro de la misma carpeta:
     - `/P1/Reporte_Practica_01_Equipo3_6CM1.docx`
     - `/P1/Reporte_Practica_01_Equipo3_6CM1.pdf`
     - `/P2/Reporte_Practica_02_Equipo3_6CM1.docx`
     - `/P2/Reporte_Practica_02_Equipo3_6CM1.pdf`
     - `/P3/Reporte_Practica_03_Equipo3_6CM1.docx`
     - `/P3/Reporte_Practica_03_Equipo3_6CM1.pdf`
     - `/P4/Reporte_Practica_04_Equipo3_6CM1.docx`
     - `/P4/Reporte_Practica_04_Equipo3_6CM1.pdf`

---

### 4. SCRIPT EN PYTHON PARA GENERACIÓN Y CONVERSIÓN (OPCIONAL/AUXILIAR)

Si necesitas ejecutar código Python directamente para construir los archivos `.docx` y `.pdf`, utiliza el siguiente esquema:

```python
import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx2pdf import convert

def crear_reporte_practica(folder_path, num_practica, titulo_practica, fecha_entrega):
    doc = Document()
    
    # Estilos generales
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    
    # ------------------- PORTADA -------------------
    # Encabezado con logos
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo_path = os.path.join(folder_path, "logo_institucional.png")
    if os.path.exists(logo_path):
        p_logo.add_run().add_picture(logo_path, width=Inches(1.5))
        
    p_titulo = doc.add_paragraph()
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = p_titulo.add_run(f"\nREPORTE DE PRÁCTICA Nº {num_practica}\n{titulo_practica.upper()}\n")
    run_t.bold = True
    run_t.font.size = Pt(16)
    
    p_datos = doc.add_paragraph()
    p_datos.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_datos.add_run("GRUPO: 6CM1\n").bold = True
    p_datos.add_run("EQUIPO NÚMERO: 3\n\n").bold = True
    p_datos.add_run("INTEGRANTES:\nContreras Martinez Raul\nMoreno López Victor Eduardo\n\n").bold = True
    p_datos.add_run(f"FECHA DE ENTREGA: {fecha_entrega}\n")
    
    doc.add_page_break()
    
    # ------------------- INTRODUCCIÓN TEÓRICA -------------------
    doc.add_heading('1. Introducción Teórica', level=1)
    p_intro = doc.add_paragraph(
        "Aquí va el desarrollo de la introducción teórica de mínimo 1 cuartilla y máximo 3 cuartillas, "
        "explicando los conceptos clave del microcontrolador, periféricos y CodeVisionAVR..."
    )
    
    # ------------------- CÓDIGO C -------------------
    doc.add_heading('2. Código de Configuración y Programa Principal', level=1)
    p_code = doc.add_paragraph()
    run_code = p_code.add_run(
        "// Configuración de Periféricos y Código C en CodeVisionAVR\n"
        "#include <mega328p.h>\n"
        "#include <delay.h>\n\n"
        "void main(void) {\n"
        "    // Inicialización de puertos\n"
        "    DDRB = 0xFF;\n"
        "    while (1) {\n"
        "        // Lógica principal\n"
        "    }\n"
        "}"
    )
    run_code.font.name = 'Courier New'
    run_code.font.size = Pt(9.5)
    
    # ------------------- CIRCUITO ELÉCTRICO -------------------
    doc.add_heading('3. Circuito Eléctrico Simulado', level=1)
    circuito_path = os.path.join(folder_path, "circuito.png")
    if os.path.exists(circuito_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(circuito_path, width=Inches(5.5))
        p_cap = doc.add_paragraph("Figura 1. Diagrama del circuito eléctrico simulado en Proteus.")
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
    # ------------------- CONCLUSIONES INDIVIDUALES -------------------
    doc.add_heading('4. Conclusiones Individuales', level=1)
    doc.add_heading('Conclusión - Contreras Martinez Raul', level=2)
    doc.add_paragraph("Conclusión enfocada en la programación y estructura del código C...")
    
    doc.add_heading('Conclusión - Moreno López Victor Eduardo', level=2)
    doc.add_paragraph("Conclusión enfocada en la respuesta física del circuito simulado...")
    
    # ------------------- REFERENCIAS BIBLIOGRÁFICAS -------------------
    doc.add_heading('5. Referencias Bibliográficas', level=1)
    doc.add_paragraph("1. Microchip Technology. (2020). ATmega328P 8-bit AVR Microcontroller Datasheet.\n"
                      "2. Pavel Haiduc. (2023). CodeVisionAVR User Manual. HP InfoTech.")
    
    # Guardar DOCX y Convertir a PDF
    docx_filename = os.path.join(folder_path, f"Reporte_Practica_{num_practica:02d}_Equipo3_6CM1.docx")
    pdf_filename = os.path.join(folder_path, f"Reporte_Practica_{num_practica:02d}_Equipo3_6CM1.pdf")
    
    doc.save(docx_filename)
    try:
        convert(docx_filename, pdf_filename)
    except Exception as e:
        print(f"Error al convertir a PDF: {e}")

# Procesar P1 a P4
practicas = [
    ("P1", 1, "Título Práctica 1", "06/10/2026"),
    ("P2", 2, "Título Práctica 2", "13/10/2026"),
    ("P3", 3, "Título Práctica 3", "20/10/2026"),
    ("P4", 4, "Título Práctica 4 - CodeVision", "27/10/2026"),
]

for folder, num, titulo, fecha in practicas:
    if os.path.exists(folder):
        crear_reporte_practica(folder, num, titulo, fecha)
```

Proceder con la generación automática de los reportes para las carpetas `P1`, `P2`, `P3` y `P4` respetando las pautas anteriores.
```