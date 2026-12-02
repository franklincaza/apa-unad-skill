# apa-unad · Trabajos APA 7 con plantilla UNAD

Skill para **Claude Code** y **Claude Desktop / claude.ai** que convierte cualquier contenido (un borrador, un .docx desordenado, notas o un Markdown) en un **trabajo en Word listo para entregar**. Aplica las **normas APA 7.ª edición** y la **identidad visual de la UNAD**: franja azul con curva naranja y logo arriba, y franja azul abajo.

![vista previa](docs/vista_previa.jpg)

## Qué hace

- Arma la portada APA 7 de estudiante con los datos de la UNAD: escuela, programa, curso, grupo, tutor y fecha.
- Da formato a todo el documento: hoja carta, Times New Roman 12, interlineado doble, sangría de 0,5″ y número de página.
- Aplica los títulos APA de los niveles 1 a 5.
- Numera tablas y figuras en formato APA, con *Nota.*. Las tablas pueden llevar un encabezado sombreado y una columna «semáforo» para prioridades.
- Pone las referencias con sangría francesa y las ordena alfabéticamente de forma automática.
- Permite agregar anexos y un índice automático (opcional).
- Antes de generar el documento, Claude revisa las citas y referencias: et al., «y» en lugar de «&», DOI, tildes y que coincidan las citas con las referencias.

## Instalación

### Claude Code

Como plugin:

```bash
/plugin marketplace add franklincaza/apa-unad-skill
/plugin install apa-unad@apa-unad
```

O copiando la skill a mano:

```bash
git clone https://github.com/franklincaza/apa-unad-skill.git
cp -r apa-unad-skill/skills/apa-unad ~/.claude/skills/
npm install --prefix ~/.claude/skills/apa-unad/scripts
```

Requiere Node.js 18 o superior. La librería `docx` se instala con el `npm install` anterior. Si usas la instalación como plugin, Claude la instala la primera vez que la necesite.

### Claude Desktop / claude.ai

1. Descarga `apa-unad.zip` desde [Releases](https://github.com/franklincaza/apa-unad-skill/releases) o desde la carpeta `dist/`.
2. En Claude, ve a **Configuración → Capacidades → Skills → Subir skill** y selecciona el zip.
3. Activa la skill. No necesitas instalar nada más, porque el entorno de Claude ya trae Node y `docx`.

## Uso

Pídele a Claude cosas como:

> Aplica normas APA a este trabajo y déjalo listo para entregar con la plantilla de la UNAD *(adjunta el .docx)*

> Haz el informe de la Tarea 3 de Física General con normas APA. Curso 100413, grupo 100413_45, tutor Juan Pérez.

También puedes usar el generador directamente:

```bash
node skills/apa-unad/scripts/generar_apa.js mi_trabajo.json  Entrega.docx
node skills/apa-unad/scripts/generar_apa.js mi_trabajo.md    Entrega.docx
```

Ejemplos incluidos en `skills/apa-unad/ejemplos/`:

| Archivo | Qué muestra |
|---|---|
| `ejemplo.json` | Todos los bloques: títulos de nivel 1 a 5, listas, cita en bloque, tabla con semáforo, figura, referencias, anexo e índice |
| `ejemplo.md` | El mismo flujo escrito en Markdown con front matter |
| `caso_nutricol_sgsst.json` | Un trabajo real completo (Plan de mejora del SG-SST) |

La referencia completa de bloques y opciones está en [`skills/apa-unad/SKILL.md`](skills/apa-unad/SKILL.md). La guía de citas y referencias APA 7 en español (con plantillas para OVI de la UNAD, leyes colombianas, normas ICONTEC, etc.) está en [`referencia/guia_apa7.md`](skills/apa-unad/referencia/guia_apa7.md).

## Opciones principales (`config`)

| Opción | Por defecto | Descripción |
|---|---|---|
| `fuente` | `Times New Roman` | También Calibri, Arial o Georgia. Con Calibri y Arial el tamaño pasa a 11 pt. |
| `bandas_unad` | `true` | Con `false` el documento queda en APA puro, sin la plantilla gráfica. |
| `color_tablas` | `true` | Con `false` las tablas quedan en blanco y negro. |
| `indice` | `false` | Agrega una tabla de contenido. Word la llena al abrir el archivo y pregunta si quieres actualizar los campos; responde **Sí**. |

## Estructura

```
.claude-plugin/          manifiestos del plugin de Claude Code
skills/apa-unad/
  SKILL.md               instrucciones para Claude
  scripts/generar_apa.js generador (Node + docx)
  assets/                bandas y logo de la plantilla UNAD
  referencia/            guía APA 7
  ejemplos/              JSON y Markdown de ejemplo
dist/apa-unad.zip        paquete para subir a Claude Desktop / claude.ai
```

---
Las imágenes institucionales pertenecen a la Universidad Nacional Abierta y a Distancia (UNAD) y se incluyen solo para uso académico de sus estudiantes.
