#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_elp.py
============
Genera el portafolio CDD B2 completo de Noemí en dos formatos:

  1. Portafolio_CDD_B2_Historia_Espana.elp
     Proyecto eXeLearning importable (formato ODE 2.0, 9 páginas, tema EstiloPortafolio).

  2. Portafolio_CDD_B2_Historia_Espana.docx  (requiere python-docx)
     Documento Word basado en la plantilla oficial de la CM.

Uso:
    python build_elp.py

Requisitos:
    - Python 3.8+
    - python-docx  (pip install python-docx)  → solo para el .docx
    - EstiloPortafolioCDD.zip en el mismo directorio (tema oficial)
    - PLANTILLA PORTAFOLIO NIVEL B.docx en el mismo directorio
"""

import zipfile
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ELP_PATH   = os.path.join(SCRIPT_DIR, "Portafolio_CDD_B2_Historia_Espana.elp")
DOCX_PATH  = os.path.join(SCRIPT_DIR, "Portafolio_CDD_B2_Historia_Espana.docx")
ESTILO_ZIP = os.path.join(SCRIPT_DIR, "EstiloPortafolioCDD.zip")
PLANTILLA_DOCX = os.path.join(SCRIPT_DIR, "PLANTILLA PORTAFOLIO NIVEL B.docx")

# ─────────────────────────────────────────────────────────────────────────────
#  DATOS DE NOEMÍ  ← rellenar antes de entregar
# ─────────────────────────────────────────────────────────────────────────────
APELLIDOS_NOMBRE = "Álvarez Lorenzo, Noemí"   # sustituir por apellidos reales
TIPO_CENTRO      = "Público"
CENTRO           = "[28032353] [CEIP Miguel Hernández]"
CUERPO           = "Maestros"
ESPECIALIDAD     = "Educación Primaria / Ciencias Sociales"
ETAPA            = "Educación Primaria"
NIVEL_CDD        = "B2"

# ─────────────────────────────────────────────────────────────────────────────
#  IDs FIJOS  (copiados de la plantilla oficial PlantillaPortafolioCDD.elpx)
# ─────────────────────────────────────────────────────────────────────────────

# IDs de proyecto
ODE_ID         = "20260530120000NOEMI1"
ODE_VERSION_ID = "20260530120001NOEMI2"

# IDs de páginas (iguales a la plantilla para máxima compatibilidad)
PG_PORTADA  = "page-mn5s9s5o-pfkrvypja"
PG_PERFIL   = "page-mn5s9s5q-00zep4gi6"
PG_EVIDENCIAS = "page-mn5s9s5r-u781whjqz"
PG_AREA1    = "page-mn5s9s5s-obbyskied"
PG_AREA2    = "page-mn5s9s5t-humgy1r2x"
PG_AREA3    = "page-mn5s9s5u-xc3895tmc"
PG_AREA4    = "page-mn5s9s5u-8bv4nhrt0"
PG_AREA5    = "page-mn5s9s5u-gdqdcst7e"
PG_AREA6    = "page-mn5s9s5v-msyczxcyf"

# IDs de bloques
BK_PORTADA    = "20260224165759OTRYHR"
BK_PERFIL     = "20260224165759RIDVUO"
BK_EVIDENCIAS = "20260224165759JRWQLH"
BK_AREA1      = "20260224165759PSUQKW"
BK_AREA2      = "20260224165759PMPLQL"
BK_AREA3      = "20260224165759ZCXZYD"
BK_AREA4      = "20260224165759MMULSB"
BK_AREA5      = "20260224165759JQJLGN"
BK_AREA6      = "20260224165759GLEYZI"

# IDs de iDevices
ID_PORTADA    = "20260218235334022ZDD"
ID_PERFIL     = "202602190013499278ZD"
ID_EVIDENCIAS = "20260219001829740ZA6"
ID_AREA1      = "20260218235955753LZC"
ID_AREA2      = "20260219001008044LHI"
ID_AREA3      = "20260219001110076VAL"
ID_AREA4      = "202602190012039744GL"
ID_AREA5      = "202602190012174786SH"
ID_AREA6      = "20260219001255844N5A"

# ─────────────────────────────────────────────────────────────────────────────
#  CONTENIDOS TEXTUALES
# ─────────────────────────────────────────────────────────────────────────────

HTML_PORTADA = """\
<div class="exe-text-template"><div class="textIdeviceContent">
<div class="exe-text-activity">
<div><p>El portafolio es el documento que recoge la trayectoria del docente y sirve de guía para la posterior revisión de las evidencias. El portafolio constituye un requisito indispensable; sin su entrega y validación completa no se procederá a la evaluación de las evidencias de aula.</p>
<p>Además de los datos requeridos en la plantilla, el portafolio deberá incluir una breve descripción de las evidencias correspondientes a cada una de las seis áreas del Marco de Referencia de la Competencia Digital Docente (MRCDD). Cada descripción tendrá una extensión máxima de 150 palabras y deberá explicar el contenido del vídeo que se entregará posteriormente como evidencia.</p>
<p>Una vez entregado el portafolio y evaluado como correcto, el docente podrá realizar la entrega de las evidencias en el plazo establecido.</p></div>
</div></div></div>"""

HTML_PERFIL = f"""\
<div class="exe-text-template"><div class="textIdeviceContent">
<div class="exe-text-activity">
<div><h4>Datos profesionales:</h4>
<table border="1" class="exe-table-minimalist" style="width: 85.1101%; height: 246px; border-color: #000000; border-style: solid; margin-left: auto; margin-right: auto;">
<tbody>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">APELLIDOS Y NOMBRE: {APELLIDOS_NOMBRE}</td></tr>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">CUERPO: {CUERPO}</td></tr>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">ESPECIALIDAD: {ESPECIALIDAD}</td></tr>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">CENTRO DE TRABAJO: {CENTRO} (TIPO: {TIPO_CENTRO})</td></tr>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">ETAPA EDUCATIVA: {ETAPA}</td></tr>
<tr style="height: 41px;"><td style="width: 100%; height: 41px; border-color: #000000; border-style: solid;">NIVEL DE COMPETENCIA DIGITAL DOCENTE QUE POSEO: {NIVEL_CDD}</td></tr>
</tbody>
</table></div>
</div></div></div>"""

HTML_EVIDENCIAS = """\
<div class="exe-text-template"><div class="textIdeviceContent">
<div class="exe-text-activity">
<div><p>En cada área debes describir la evidencia que vas a presentar. La descripción no debe exceder de 150 palabras.</p></div>
</div></div></div>"""

HTML_PLACEHOLDER = """\
<div class="exe-text-template"><div class="textIdeviceContent">
<div class="exe-text-activity">
<div><table border="1" style="width: 100%; height: 91px;">
<tbody>
<tr style="height: 91px;">
<td style="width: 99.9132%; height: 91px; vertical-align: top;">Describe brevemente el contenido del vídeo que se entregará posteriormente como evidencia (máximo 150 palabras).</td>
</tr>
</tbody>
</table></div>
</div></div></div>"""

# Área 2 — texto completo de Noemí (Historia Contemporánea de España)
HTML_AREA2 = """\
<div class="exe-text-template"><div class="textIdeviceContent">
<div class="exe-text-activity">
<div>
<p>El diseño, selección y modificación de contenidos digitales constituye un eje metodológico vertebrador en el área de Ciencias Sociales, y de manera especial en la enseñanza de la Historia Contemporánea de España en la etapa de Primaria. En esta sección se aportan las evidencias de desempeño relativas al Área 2, demostrando un nivel de dominio B2 mediante la aportación de secuencias de aprendizaje estructuradas, accesibles e interactivas, incorporadas de forma operativa en el Aula Virtual institucional.</p>
<p>Los contenidos seleccionados han sido diseñados atendiendo a los objetivos del currículo de Ciencias Sociales de la Comunidad de Madrid, desarrollado en el marco de la LOMLOE, promoviendo competencias de pensamiento histórico, comprensión crítica del pasado reciente de España (siglos XX y XXI) y construcción de la identidad democrática. Asimismo, se garantiza la accesibilidad universal mediante la aplicación de las pautas DUA y el estricto respeto a los derechos de propiedad intelectual y gestión de licencias Creative Commons.</p>
<hr/>
<h4>Recursos presentados (3 propios + 1 adaptado):</h4>
<p><strong>1. Unidad Didáctica Interactiva “La España del siglo XX: de la Restauración a la Guerra Civil” (Creación Propia):</strong> Desarrollada en eXeLearning para 6.º de Primaria. Incorpora actividades SCORM autoevaluables (líneas temporales, huecos) sobre los principales hitos del primer tercio del siglo XX en España (Restauración, Segunda República, Guerra Civil). Licencia: <strong>CC BY-SA 4.0</strong>.</p>
<p><strong>2. Vídeo Interactivo “La Transición Española (1975–1982)” (Creación Propia):</strong> Diseñado mediante H5P integrado en Moodle para 6.º de Primaria. Preguntas de opción múltiple insertadas en la línea temporal del vídeo que obligan al alumnado a reflexionar antes de continuar. Licencia: <strong>Copyright propio</strong>.</p>
<p><strong>3. Presentación Interactiva “La Edad Contemporánea” (Creación Propia):</strong> Diseñada en Genially para 6.º de Primaria. Recorre los grandes periodos de la Historia Contemporánea (Revolución Francesa, Revolución Industrial, Guerras Mundiales) con navegación interactiva y elementos visuales accesibles (alto contraste, botones explícitos). Licencia: <strong>CC BY-NC-ND</strong>.<br/>
Acceso: <a href="https://view.genially.com/6a1b0ec152dc8f7cac49873e" target="_blank">https://view.genially.com/6a1b0ec152dc8f7cac49873e</a></p>
<p><strong>4. Tarjetas de Vocabulario “Personajes de la Historia de España contemporánea” (Adaptación Sustancial):</strong> Modificación de un recurso REA de Procomún (Autor original: J. Gómez). Adaptado para 6.º de Primaria mediante: (a) tipografía <strong>OpenDyslexic</strong> para alumnado con dificultades lectoescritoras; (b) simplificación léxica de las definiciones biográficas; y (c) <strong>pistas de audio</strong> propias de la docente (canal dual DUA). Autoría original visible al final del recurso.</p>
<hr/>
<p><strong>Vídeo de evidencia (Mediateca EducaMadrid):</strong><br/>
Enlace: <em>[Pegar aquí la URL del vídeo en la Mediateca de EducaMadrid]</em><br/>
Contraseña: <em>[Indicar aquí la contraseña configurada en «Acceso con contraseña»]</em><br/>
Duración: máx. 4 minutos | Formato: .MP4 horizontal | Acceso restringido con contraseña.</p>
</div>
</div></div></div>"""


# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS XML
# ─────────────────────────────────────────────────────────────────────────────

def cdata(text):
    """Envuelve texto en CDATA para htmlView/jsonProperties."""
    return f"<![CDATA[{text}]]>"


def json_text(html_content):
    """jsonProperties mínimo para iDevice de tipo 'text'."""
    safe = html_content.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n")
    return (
        '{"textInfoDurationInput":"","textInfoDurationTextInput":"Duración",'
        '"textInfoParticipantsInput":"","textInfoParticipantsTextInput":"Agrupamiento",'
        f'"textTextarea":"{safe}",'
        '"textFeedbackInput":"Mostrar retroalimentación","textFeedbackTextarea":""}'
    )


def make_nav_props(title_page, title_node="", visibility="true", hide_title="false"):
    return f"""\
  <odeNavStructureProperties>
    <odeNavStructureProperty><key>titlePage</key><value>{title_page}</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>visibility</key><value>{visibility}</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>highlight</key><value>false</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>hidePageTitle</key><value>{hide_title}</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>editableInPage</key><value>false</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>titlePage</key><value>{title_page}</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>titleNode</key><value>{title_node}</value></odeNavStructureProperty>
    <odeNavStructureProperty><key>titleHtml</key><value></value></odeNavStructureProperty>
    <odeNavStructureProperty><key>description</key><value></value></odeNavStructureProperty>
  </odeNavStructureProperties>"""


def make_pag_props():
    return """\
      <odePagStructureProperties>
        <odePagStructureProperty><key>visibility</key><value>true</value></odePagStructureProperty>
        <odePagStructureProperty><key>teacherOnly</key><value>false</value></odePagStructureProperty>
        <odePagStructureProperty><key>allowToggle</key><value>true</value></odePagStructureProperty>
        <odePagStructureProperty><key>minimized</key><value>false</value></odePagStructureProperty>
        <odePagStructureProperty><key>cssClass</key><value></value></odePagStructureProperty>
      </odePagStructureProperties>"""


def make_comp_props():
    return """\
          <odeComponentsProperties>
            <odeComponentsProperty><key>visibility</key><value>true</value></odeComponentsProperty>
            <odeComponentsProperty><key>teacherOnly</key><value>false</value></odeComponentsProperty>
            <odeComponentsProperty><key>cssClass</key><value></value></odeComponentsProperty>
          </odeComponentsProperties>"""


def make_component(page_id, block_id, idev_id, html_content, json_content, order=1):
    return f"""\
        <odeComponent>
          <odePageId>{page_id}</odePageId>
          <odeBlockId>{block_id}</odeBlockId>
          <odeIdeviceId>{idev_id}</odeIdeviceId>
          <odeIdeviceTypeName>text</odeIdeviceTypeName>
          <htmlView>{cdata(html_content)}</htmlView>
          <jsonProperties>{cdata(json_content)}</jsonProperties>
          <odeComponentsOrder>{order}</odeComponentsOrder>
{make_comp_props()}
        </odeComponent>"""


def make_block(page_id, block_id, block_name, icon, component_xml, order=1):
    return f"""\
    <odePagStructure>
      <odePageId>{page_id}</odePageId>
      <odeBlockId>{block_id}</odeBlockId>
      <blockName>{block_name}</blockName>
      <iconName>{icon}</iconName>
      <odePagStructureOrder>{order}</odePagStructureOrder>
{make_pag_props()}
      <odeComponents>
{component_xml}
      </odeComponents>
    </odePagStructure>"""


def make_page(page_id, page_name, parent_id, order, block_xml, title_node=""):
    return f"""\
<odeNavStructure>
  <odePageId>{page_id}</odePageId>
  <odeParentPageId>{parent_id}</odeParentPageId>
  <pageName>{page_name}</pageName>
  <odeNavStructureOrder>{order}</odeNavStructureOrder>
{make_nav_props(page_name, title_node)}
  <odePagStructures>
{block_xml}
  </odePagStructures>
</odeNavStructure>"""


# ─────────────────────────────────────────────────────────────────────────────
#  ENSAMBLAJE DEL content.xml
# ─────────────────────────────────────────────────────────────────────────────

def build_content_xml():
    # Página: Portada
    comp_portada = make_component(PG_PORTADA, BK_PORTADA, ID_PORTADA,
                                  HTML_PORTADA, json_text(HTML_PORTADA))
    blk_portada  = make_block(PG_PORTADA, BK_PORTADA, "Contenido del portafolio",
                               "ads_click", comp_portada)
    pg_portada   = make_page(PG_PORTADA, "Portafolio digital docente", "", 0, blk_portada)

    # Página: Perfil docente
    comp_perfil  = make_component(PG_PERFIL, BK_PERFIL, ID_PERFIL,
                                  HTML_PERFIL, json_text(HTML_PERFIL))
    blk_perfil   = make_block(PG_PERFIL, BK_PERFIL, "Define tu perfil docente",
                               "School", comp_perfil)
    pg_perfil    = make_page(PG_PERFIL, "Perfil docente", "", 1, blk_perfil, "Perfil docente")

    # Página: Evidencias (intro)
    comp_evid    = make_component(PG_EVIDENCIAS, BK_EVIDENCIAS, ID_EVIDENCIAS,
                                  HTML_EVIDENCIAS, json_text(HTML_EVIDENCIAS))
    blk_evid     = make_block(PG_EVIDENCIAS, BK_EVIDENCIAS, "Evidencias de aula",
                               "search", comp_evid)
    pg_evid      = make_page(PG_EVIDENCIAS, "Evidencias", "", 2, blk_evid, "Evidencias")

    # Páginas de áreas (hijas de Evidencias)
    areas = [
        (PG_AREA1, BK_AREA1, ID_AREA1, 0,
         "Área 1: Compromiso profesional",
         "Evidencia: Gestión, Colaboración y Comunicación Profesional",
         HTML_PLACEHOLDER),
        (PG_AREA2, BK_AREA2, ID_AREA2, 1,
         "Área 2: Contenidos digitales",
         "Evidencia: Creación o Adaptación de Contenidos Digitales",
         HTML_AREA2),
        (PG_AREA3, BK_AREA3, ID_AREA3, 2,
         "Área 3: Enseñanza y aprendizaje",
         "Evidencia: Gestión y Dinamización del Aprendizaje Digital",
         HTML_PLACEHOLDER),
        (PG_AREA4, BK_AREA4, ID_AREA4, 3,
         "Área 4: Evaluación y retroalimentación",
         "Evidencia: Estrategias de Evaluación y Retroalimentación Digital",
         HTML_PLACEHOLDER),
        (PG_AREA5, BK_AREA5, ID_AREA5, 4,
         "Área 5: Empoderamiento del alumnado",
         "Evidencia: Empoderamiento del alumnado",
         HTML_PLACEHOLDER),
        (PG_AREA6, BK_AREA6, ID_AREA6, 5,
         "Área 6: Desarrollo de la competencia digital del alumnado",
         "Evidencia: Desarrollo de la competencia digital del alumnado",
         HTML_PLACEHOLDER),
    ]

    area_pages = []
    for pg_id, bk_id, id_id, order, name, bname, html in areas:
        comp = make_component(pg_id, bk_id, id_id, html, json_text(html))
        blk  = make_block(pg_id, bk_id, bname, "", comp)
        pg   = make_page(pg_id, name, PG_EVIDENCIAS, order, blk, name)
        area_pages.append(pg)

    all_pages = "\n".join([pg_portada, pg_perfil, pg_evid] + area_pages)

    return f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE ode SYSTEM "content.dtd">
<ode xmlns="http://www.intef.es/xsd/ode" version="2.0">
<userPreferences>
  <userPreference>
    <key>theme</key>
    <value>EstiloPortafolio</value>
  </userPreference>
</userPreferences>
<odeResources>
  <odeResource><key>odeId</key><value>{ODE_ID}</value></odeResource>
  <odeResource><key>odeVersionId</key><value>{ODE_VERSION_ID}</value></odeResource>
  <odeResource><key>exe_version</key><value>3.0</value></odeResource>
</odeResources>
<odeProperties>
  <odeProperty><key>pp_title</key><value>Portafolio de la Competencia Digital Docente</value></odeProperty>
  <odeProperty><key>pp_subtitle</key><value>Evidencias presentadas para acreditar un nivel B2 de CDD</value></odeProperty>
  <odeProperty><key>pp_description</key><value>Portafolio CDD B2 de {APELLIDOS_NOMBRE}. Especialidad: {ESPECIALIDAD}. Etapa: {ETAPA}. Centro: {CENTRO}.</value></odeProperty>
  <odeProperty><key>pp_lang</key><value>es</value></odeProperty>
  <odeProperty><key>pp_theme</key><value>EstiloPortafolio</value></odeProperty>
  <odeProperty><key>pp_exelearning_version</key><value>v4.0.0-beta3</value></odeProperty>
  <odeProperty><key>pp_addExeLink</key><value>true</value></odeProperty>
  <odeProperty><key>pp_addPagination</key><value>false</value></odeProperty>
  <odeProperty><key>pp_addSearchBox</key><value>false</value></odeProperty>
  <odeProperty><key>pp_addAccessibilityToolbar</key><value>true</value></odeProperty>
  <odeProperty><key>pp_addMathJax</key><value>false</value></odeProperty>
  <odeProperty><key>exportSource</key><value>true</value></odeProperty>
  <odeProperty><key>pp_globalFont</key><value>default</value></odeProperty>
</odeProperties>
<odeNavStructures>
{all_pages}
</odeNavStructures>
</ode>"""


# ─────────────────────────────────────────────────────────────────────────────
#  content.dtd  mínima
# ─────────────────────────────────────────────────────────────────────────────
CONTENT_DTD = """\
<?xml version="1.0" encoding="UTF-8"?>
<!ELEMENT ode (userPreferences?, odeResources?, odeProperties?, odeNavStructures)>
<!ATTLIST ode xmlns CDATA #REQUIRED version CDATA #REQUIRED>
<!ELEMENT userPreferences (userPreference*)>
<!ELEMENT userPreference (key, value)>
<!ELEMENT odeResources (odeResource*)>
<!ELEMENT odeResource (key, value)>
<!ELEMENT odeProperties (odeProperty*)>
<!ELEMENT odeProperty (key, value)>
<!ELEMENT odeNavStructures (odeNavStructure*)>
<!ELEMENT odeNavStructure (odePageId, odeParentPageId, pageName, odeNavStructureOrder,
    odeNavStructureProperties?, odePagStructures)>
<!ELEMENT odeNavStructureProperties (odeNavStructureProperty*)>
<!ELEMENT odeNavStructureProperty (key, value)>
<!ELEMENT odePagStructures (odePagStructure*)>
<!ELEMENT odePagStructure (odePageId, odeBlockId, blockName, iconName?, odePagStructureOrder,
    odePagStructureProperties?, odeComponents)>
<!ELEMENT odePagStructureProperties (odePagStructureProperty*)>
<!ELEMENT odePagStructureProperty (key, value)>
<!ELEMENT odeComponents (odeComponent*)>
<!ELEMENT odeComponent (odePageId, odeBlockId, odeIdeviceId, odeIdeviceTypeName,
    htmlView, jsonProperties, odeComponentsOrder, odeComponentsProperties?)>
<!ELEMENT odeComponentsProperties (odeComponentsProperty*)>
<!ELEMENT odeComponentsProperty (key, value)>
<!ELEMENT key (#PCDATA)>
<!ELEMENT value (#PCDATA)>
<!ELEMENT odePageId (#PCDATA)>
<!ELEMENT pageName (#PCDATA)>
<!ELEMENT odeParentPageId (#PCDATA)>
<!ELEMENT odeNavStructureOrder (#PCDATA)>
<!ELEMENT odeBlockId (#PCDATA)>
<!ELEMENT blockName (#PCDATA)>
<!ELEMENT iconName (#PCDATA)>
<!ELEMENT odePagStructureOrder (#PCDATA)>
<!ELEMENT odeIdeviceId (#PCDATA)>
<!ELEMENT odeIdeviceTypeName (#PCDATA)>
<!ELEMENT htmlView (#PCDATA)>
<!ELEMENT jsonProperties (#PCDATA)>
<!ELEMENT odeComponentsOrder (#PCDATA)>
"""


# ─────────────────────────────────────────────────────────────────────────────
#  CONSTRUCCIÓN DEL .elp
# ─────────────────────────────────────────────────────────────────────────────

def build_elp():
    content_xml = build_content_xml()

    with zipfile.ZipFile(ELP_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("content.xml", content_xml.encode("utf-8"))
        zf.writestr("content.dtd", CONTENT_DTD.encode("utf-8"))

        # Incrustar el estilo oficial desde EstiloPortafolioCDD.zip
        if os.path.exists(ESTILO_ZIP):
            with zipfile.ZipFile(ESTILO_ZIP, "r") as estilo_zf:
                for name in estilo_zf.namelist():
                    data = estilo_zf.read(name)
                    zf.writestr(f"theme/{name}", data)
            print(f"     [OK] Estilo EstiloPortafolio embebido desde {ESTILO_ZIP}")
        else:
            print(f"     [AVISO] No se encontró {ESTILO_ZIP} — el estilo NO se incrustará.")
            print("             eXeLearning necesitará tener el estilo instalado manualmente.")

        # Carpetas de la plantilla oficial
        for folder in ["html/", "content/css/", "content/img/", "libs/", "idevices/text/"]:
            zf.writestr(folder + ".gitkeep", b"")

    print(f"[OK] .elp generado: {ELP_PATH}")

    # Verificación
    with zipfile.ZipFile(ELP_PATH, "r") as zf:
        names = zf.namelist()
    for r in ["content.xml", "content.dtd"]:
        print(f"     {'[OK]' if r in names else '[FALTA]'}  {r}")

    # Verificar páginas
    import re
    with zipfile.ZipFile(ELP_PATH, "r") as zf:
        xml = zf.read("content.xml").decode("utf-8")
    pages = re.findall(r"<pageName>(.*?)</pageName>", xml)
    print(f"     Páginas encontradas: {len(pages)}")
    for p in pages:
        print(f"       · {p}")


# ─────────────────────────────────────────────────────────────────────────────
#  CONSTRUCCIÓN DEL .docx
# ─────────────────────────────────────────────────────────────────────────────

def build_docx():
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        import copy
    except ImportError:
        print("[AVISO] python-docx no instalado. Instalando…")
        os.system(f'"{sys.executable}" -m pip install python-docx -q')
        try:
            from docx import Document
            from docx.shared import Pt, RGBColor, Cm
            from docx.enum.text import WD_ALIGN_PARAGRAPH
        except ImportError:
            print("[ERROR] No se pudo instalar python-docx.")
            return

    # Partir de la plantilla oficial si existe
    if os.path.exists(PLANTILLA_DOCX):
        doc = Document(PLANTILLA_DOCX)
        print(f"     [OK] Usando plantilla oficial: {PLANTILLA_DOCX}")

        # Rellenar tabla de datos personales (Tabla 0)
        tabla = doc.tables[0]
        datos = {
            "Nombre y Apellidos": APELLIDOS_NOMBRE,
            "Tipo de centro": TIPO_CENTRO,
            "Centro Educativo": CENTRO,
            "Cuerpo Docente": CUERPO,
            "Especialidad": ESPECIALIDAD,
            "Etapa Educativa": ETAPA,
            "Nivel de Competencia Digital Docente": NIVEL_CDD,
        }
        for row in tabla.rows:
            celda_izq = row.cells[0].text.strip()
            for clave, valor in datos.items():
                if clave in celda_izq:
                    # Escribir en la celda derecha (col 1) si existe, si no en la misma
                    target = row.cells[1] if len(row.cells) > 1 else row.cells[0]
                    target.paragraphs[0].clear()
                    target.paragraphs[0].add_run(valor)
                    break

        # Rellenar las áreas — párrafos P3(Área1), P5(Área2), P8(Área3), P10(Área4), P12(Área5), P14(Área6)
        area2_texto = (
            "En esta evidencia de Área 2 se presentan cuatro contenidos digitales "
            "sobre Historia Contemporánea de España (ss. XX-XXI) integrados en el Aula "
            "Virtual Moodle: (1) Unidad didáctica interactiva en eXeLearning «La España "
            "del siglo XX» (CC BY-SA 4.0); (2) Vídeo interactivo H5P «La Transición "
            "Española 1975-1982» (Copyright propio); (3) Presentación interactiva en "
            "Genially «La Edad Contemporánea» (CC BY-NC-ND); y (4) Tarjetas de "
            "vocabulario adaptadas de un REA de Procomún (J. Gómez), con tipografía "
            "OpenDyslexic y audio DUA. El vídeo de evidencia muestra los cuatro recursos "
            "publicados en el Aula Virtual, con justificación curricular (LOMLOE, CM), "
            "licencias visibles, interactividad y accesibilidad."
        )

        # Localizar el párrafo del Área 2 y el siguiente vacío para rellenarlo
        for i, para in enumerate(doc.paragraphs):
            if "rea 2" in para.text and "Contenidos" in para.text:
                # La tabla siguiente (Tabla índice i de áreas) es la que sigue a este párrafo
                # Buscar la tabla correspondiente: tablas 1..6 son las áreas 1..6
                if len(doc.tables) > 2:
                    tabla_area2 = doc.tables[2]  # Tabla 2 = Área 2
                    if tabla_area2.rows:
                        celda = tabla_area2.rows[0].cells[0]
                        celda.paragraphs[0].clear()
                        celda.paragraphs[0].add_run(area2_texto)
                break

    else:
        print(f"     [AVISO] No se encontró {PLANTILLA_DOCX}. Generando .docx desde cero.")
        doc = Document()

        style = doc.styles["Normal"]
        style.font.name = "Calibri"
        style.font.size = Pt(11)

        doc.add_heading("PORTAFOLIO CDD B2 — COMPETENCIA DIGITAL DOCENTE", 1)
        doc.add_heading("Datos personales", 2)

        tabla = doc.add_table(rows=7, cols=2)
        tabla.style = "Table Grid"
        filas = [
            ("Nombre y Apellidos", APELLIDOS_NOMBRE),
            ("Tipo de centro", TIPO_CENTRO),
            ("Centro Educativo", CENTRO),
            ("Cuerpo Docente", CUERPO),
            ("Especialidad", ESPECIALIDAD),
            ("Etapa Educativa", ETAPA),
            ("Nivel CDD", NIVEL_CDD),
        ]
        for i, (label, valor) in enumerate(filas):
            tabla.rows[i].cells[0].text = label
            tabla.rows[i].cells[1].text = valor

        doc.add_heading("Descripción de evidencias por áreas", 2)
        doc.add_paragraph("(máximo 150 palabras por área)")

        areas_docx = [
            ("Área 1: Compromiso profesional", "[Completar]"),
            ("Área 2: Contenidos digitales", area2_texto),
            ("Área 3: Enseñanza y aprendizaje", "[Completar]"),
            ("Área 4: Evaluación y retroalimentación", "[Completar]"),
            ("Área 5: Empoderamiento del alumnado", "[Completar]"),
            ("Área 6: Desarrollo de la competencia digital del alumnado", "[Completar]"),
        ]
        for titulo, texto in areas_docx:
            doc.add_heading(titulo, 3)
            doc.add_paragraph(texto)

    doc.save(DOCX_PATH)
    print(f"[OK] .docx generado: {DOCX_PATH}")


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("=" * 65)
    print("Portafolio CDD B2 — Generador de entregables")
    print(f"Docente: {APELLIDOS_NOMBRE}")
    print(f"Especialidad: {ESPECIALIDAD} | Nivel: {NIVEL_CDD}")
    print("=" * 65)

    print("\n[1/2] Construyendo proyecto eXeLearning (.elp)…")
    build_elp()

    print("\n[2/2] Construyendo documento Word (.docx)…")
    build_docx()

    print("\n" + "=" * 65)
    print("ENTREGABLES GENERADOS:")
    print(f"  • {ELP_PATH}")
    print(f"  • {DOCX_PATH}")
    print("=" * 65)
    print("\nPRÓXIMOS PASOS PARA NOEMÍ:")
    print("  1. Instalar eXeLearning (https://exelearning.net/)")
    print("  2. En eXeLearning > Herramientas > Gestionar estilos > Importar EstiloPortafolioCDD.zip")
    print("  3. Abrir el .elp generado y verificar los 9 nodos y el estilo visual.")
    print("  4. Crear los 4 recursos en tu Aula Virtual Moodle.")
    print("  5. Grabar el screencast (.MP4, máx. 4 min) con el guion del .md.")
    print("  6. Subir el vídeo a la Mediateca EducaMadrid con contraseña.")
    print("  7. Pegar URL + contraseña en el Área 2 del .elp.")
    print("  8. Sustituir [Apellidos] y [Nombre del centro] en todos los archivos.")
    print("  9. Exportar el .elpx final y entregar en la plataforma de la CM.")
