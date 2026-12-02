---
name: apa-unad
description: Genera trabajos académicos en Word (.docx) con normas APA 7.ª edición y la plantilla visual de la UNAD (bandas azul y naranja, logo institucional). Úsala cuando pidan hacer, formatear, corregir o "pasar a APA" un trabajo, tarea, informe, ensayo, actividad o entrega de la UNAD o de cualquier curso universitario en Colombia, o cuando adjunten un trabajo para dejarlo "listo para entregar".
---

# Trabajos APA 7 con plantilla UNAD

Esta skill produce un `.docx` listo para entregar con:
- Portada APA 7 de estudiante (título, autores, escuela y universidad, programa, curso, grupo, tutor y fecha).
- Bandas institucionales UNAD en cada página: franja azul, curva naranja y logo arriba; franja azul abajo.
- Hoja carta, márgenes de 1″ (1,25″ arriba por la banda), interlineado doble, sangría de 0,5″ y número de página arriba a la derecha.
- Títulos APA en los niveles 1 a 5, tablas y figuras numeradas con *Nota.*, referencias con sangría francesa y orden alfabético automático, anexos y un índice opcional.

Todo lo hace el script `scripts/generar_apa.js`. Tú solo preparas el contenido en JSON o en Markdown.

## Flujo de trabajo

1. **Reúne el contenido.**
   - Si el usuario adjunta un trabajo (.docx, .pdf o texto), extráelo con `pandoc archivo.docx -t markdown`, o lee el PDF o el texto.
   - Conserva el contenido del usuario. Corrige la ortografía, la redacción mínima y el formato APA, pero no inventes datos ni fuentes.
   - Si falta información de la portada (curso, código, grupo, tutor, fecha), pídela en una sola pregunta. Si el usuario no está, usa `[completar]`.
2. **Revisa APA antes de escribir.** Consulta `referencia/guia_apa7.md`. Lo más común que hay que corregir:
   - «et al.» desde la primera cita cuando hay 3 o más autores.
   - «y» en lugar de «&» en textos en español.
   - Tildes en los apellidos y coherencia entre las citas del texto y la lista de referencias.
   - DOI con el formato `https://doi.org/...`, nunca enlaces de proxy de biblioteca (`bibliotecavirtual.unad.edu.co`).
   - Toda cita del texto debe estar en las referencias, y al revés. Avisa al usuario si falta alguna.
3. **Escribe el archivo de entrada.** Usa JSON (`ejemplos/ejemplo.json`) o Markdown (`ejemplos/ejemplo.md`). El Markdown es más cómodo para textos largos y el JSON da más control sobre las tablas (anchos, semáforo, columnas centradas).
4. **Genera el documento:**
   ```bash
   node <dir_skill>/scripts/generar_apa.js trabajo.json  "Nombre_Entrega.docx"
   ```
   Si falta la librería `docx`, instálala con `npm install --prefix <dir_skill>/scripts docx` y vuelve a ejecutar.
5. **Verifica el resultado** cuando haya LibreOffice disponible:
   - Convierte con `soffice --headless --convert-to pdf archivo.docx` y revisa las páginas con `pdftoppm -jpeg -r 60`.
   - Comprueba que no haya tablas cortadas sin encabezado, títulos huérfanos ni páginas en blanco.
6. **Entrega el .docx.** Resume en pocas líneas qué corregiste (APA, ortografía, referencias) y qué falta completar.

## Formato JSON

```json
{
  "salida": "Tarea2_Nombre.docx",
  "config": { "fuente": "Times New Roman", "bandas_unad": true, "color_tablas": true, "indice": false },
  "portada": {
    "titulo": "Título del trabajo",
    "autores": ["Nombre Apellido"],
    "escuela": "Escuela de Ciencias Básicas, Tecnología e Ingeniería (ECBTI)",
    "universidad": "Universidad Nacional Abierta y a Distancia (UNAD)",
    "programa": "Ingeniería Industrial",
    "curso": "Nombre del curso", "curso_codigo": "213022", "grupo": "213022A_2201",
    "tutor": "Nombre del tutor", "ciudad": "Bogotá", "fecha": "Marzo de 2026"
  },
  "bloques": [ ... ]
}
```

Bloques disponibles (un string suelto equivale a `{"p": ...}`):

| Bloque | Uso |
|---|---|
| `{"h1": "Introducción"}` … `{"h5": ...}` | Títulos APA. Nivel 1: centrado y en negrita. Nivel 2: izquierda y en negrita. Nivel 3: izquierda, negrita y cursiva. Niveles 4 y 5: con sangría y terminados en punto. |
| `{"p": "texto", "sinSangria": true}` | Párrafo. Admite `**negrita**`, `*cursiva*` y URL con enlace automático. |
| `{"lista": [...]}` / `{"numerada": [...]}` | Viñetas o lista numerada (cada lista numerada empieza en 1). |
| `{"cita_bloque": "..."}` | Cita de 40 palabras o más: con sangría y sin comillas. Pon la cita (Autor, año, p. X) al final. |
| `{"tabla": {titulo, columnas, filas, nota, anchos, centrar, semaforo}}` | Tabla APA numerada sola. `anchos` son proporciones. `semaforo` es una columna con valores Alta/Media-Alta/Media/Baja que se colorea. Usa `\n` para varias líneas en una celda. |
| `{"figura": {imagen, titulo, nota, ancho_pulgadas}}` | Figura APA numerada sola. La ruta es relativa al archivo de entrada. |
| `{"referencias": [...], "titulo": "Referencias"}` | Empieza en una página nueva, con sangría francesa y orden alfabético (`"ordenar": false` lo desactiva). |
| `{"anexo": "Anexo A", "titulo": "..."}` | Página nueva con el rótulo del anexo. |
| `{"titulo_trabajo": "..."}` | Título del trabajo en negrita al inicio del texto (APA estricto, en lugar de «Introducción»). |
| `{"salto_pagina": true}` / `"nueva_pagina": true` en cualquier título | Fuerza una página nueva. |

Opciones de `config`:
- `fuente`: Times New Roman 12 (por defecto), Calibri 11, Arial 11 o Georgia 12.
- `bandas_unad: false`: documento APA puro, sin la plantilla gráfica.
- `color_tablas: false`: tablas APA en blanco y negro.
- `indice: true`: tabla de contenido. Word la llena al abrir el archivo y pregunta si quieres actualizar los campos; responde **Sí**.

## Formato Markdown

```markdown
---
titulo: Título del trabajo
autores: Autor Uno; Autor Dos
programa: Ingeniería Industrial
curso: Física General
curso_codigo: 100413
grupo: 100413_45
tutor: Nombre del tutor
fecha: 15 de abril de 2026
indice: false
---
# Introducción            ← nivel 1   (## nivel 2, ### nivel 3 …)
Texto del párrafo con *cursiva* y **negrita**.

Tabla: Título de la tabla
| Col A | Col B |
|---|---|
| 1 | 2 |
Nota: Elaboración propia.

![Título de la figura](grafico.png){ancho=5}
Nota: Fuente de los datos.

> Cita en bloque de 40 palabras o más… (Autor, 2020, p. 15)

# Referencias
Apellido, A. (2020). *Título del libro*. Editorial.

# Anexo A: Título del anexo
```

## Reglas de estilo que aplica la skill (APA 7 adaptada a la UNAD)
- No se usan mayúsculas sostenidas en los títulos. Se escribe «Introducción», no «INTRODUCCIÓN».
- La introducción lleva título, como se acostumbra en la UNAD. Si el docente pide APA estricto, usa `titulo_trabajo` con el título del trabajo en su lugar.
- Las tablas y figuras se mencionan en el texto antes de que aparezcan («ver Tabla 1»).
- La *Nota.* va en cursiva y el texto que la sigue va normal.
- Los títulos de tabla y figura van en cursiva y en tipo oración.
- Los números de 10 en adelante se escriben en cifras. Los decimales llevan coma (17,5) y los miles llevan punto (1.000.000), según el uso en Colombia.
- Las referencias se citan con DOI cuando exista. Los títulos de artículos van en tipo oración y con mayúscula después de los dos puntos.
