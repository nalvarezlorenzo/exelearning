# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Contexto del proyecto

Repositorio de documentos para la **Acreditación de Competencia Digital Docente (CDD) Nivel B2** de Noemí, especialidad Ciencias Sociales / Historia Contemporánea de España (ss. XX-XXI), Comunidad de Madrid.

## Comandos principales

```bash
# Regenerar el .elp (proyecto eXeLearning) y el .docx
python build_elp.py

# Verificar integridad del .elp generado
python -c "
import zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile('Portafolio_CDD_B2_Area2_Historia_Espana.elp') as zf:
    root = ET.fromstring(zf.read('content.xml'))
    pages = root.findall('.//{http://www.intef.es/xsd/ode}odeNavStructure')
    print('Paginas:', len(pages), '(esperadas: 4)')
    print('OK' if len(pages) == 4 else 'ERROR')
"

# Instalar dependencia opcional para el .docx
pip install python-docx
```

## Arquitectura

`build_elp.py` es el único script activo. Genera dos entregables desde contenidos textuales embebidos:

- **`build_elp()`** → produce el `.elp` (ZIP con `content.xml` ODE 2.0 + `content.dtd` + `index.html` + carpetas vacías recomendadas).
- **`build_docx()`** → produce el `.docx` usando `python-docx`; si no está instalado lo intala automáticamente; si falla, el `.md` es el respaldo garantizado.

### Formato ODE 2.0 (`.elp`)

El `.elp` es un ZIP. Su `content.xml` sigue el esquema `http://www.intef.es/xsd/ode` versión `2.0`:

```
<ode>
  <odeResources>   ← odeId, odeVersionId (14 dígitos + 6 alfanuméricos), eXeVersion
  <odeProperties>  ← pp_title, pp_author, pp_subject, pp_description
  <odeNavStructures>
    <odeNavStructure>   ← una por página/nodo
      <odePagStructures>
        <odePagStructure>   ← bloque
          <odeComponents>
            <odeComponent>  ← iDevice: odeIdeviceTypeName, htmlView (HTML escapado), jsonProperties (JSON escapado)
```

Orden de hijos de `<ode>` es fijo: `odeResources → odeProperties → odeNavStructures`.  
Los IDs siguen el patrón `YYYYMMDDHHmmss` + 6 chars `[A-Z0-9]`.

### Árbol de nodos del portafolio

| Nodo | iDevice | Contenido |
|---|---|---|
| Área 2: Contenidos Digitales | `text` | Declaración pedagógica general (LOMLOE/DUA) |
| 2.1. Creaciones Propias | `text` | Fichas técnicas de los 3 recursos propios |
| 2.2. Recurso Adaptado | `text` | Adaptación REA Procomún (OpenDyslexic + audio DUA) |
| 2.3. Vídeo de la Evidencia | `text` | URL Mediateca EducaMadrid + contraseña |

## Entregables

| Archivo | Propósito |
|---|---|
| `Portafolio_CDD_B2_Area2_Historia_Espana.elp` | Proyecto eXeLearning importable (abrir con https://exelearning.net/) |
| `Portafolio_CDD_B2_Area2_Historia_Espana.docx` | Documento Word para copiar/pegar e imprimir |
| `Portafolio_CDD_B2_Area2_Historia_Espana.md` | Respaldo garantizado: todos los textos, guion vídeo y matriz rúbrica |
| `Guia_Oficial_Portfolio_CDD_B2_Area2.pdf` | Guía oficial fuente (especialidad Inglés — se adapta a Historia de España) |

## Pendiente manual (lo hace Noemí)

- Crear los 4 recursos reales en su Aula Virtual Moodle (H5P, Genially, flashcards)
- Grabar el screencast (.MP4 ≤4 min) siguiendo el guion del `.md`
- Subir a la Mediateca de EducaMadrid con "Acceso con contraseña"
- Pegar URL + contraseña en el nodo 2.3 del `.elp`
- Sustituir los marcadores `[Apellidos]` y `[Nombre del centro]`
