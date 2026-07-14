# Presentación Comité Ejecutivo — Julio 2026 — Diseño

## Contexto y objetivo

Convertir `presentación/WAM_Innovation_Comite_Julio2026.pptx` (9 slides, contenido de texto puro, sin imágenes embebidas, con una paleta de PowerPoint por defecto sin relación con la marca) en una presentación web de una sola página HTML, con la identidad visual de WAM Innovation ya validada en `ejemplos/ejemplo-video de fondo.html` y `ejemplos/ejemplo-contenido.html`.

Destinatario: comité ejecutivo. Prioridad explícita del solicitante (Enric Mora, Dirección de Innovación): impacto visual alto. El contenido debe ser el mismo que el del pptx; la forma de presentarlo es libre.

## Fuentes de contenido

- `presentación/WAM_Innovation_Comite_Julio2026.pptx` — contenido textual autoritativo (extraído del XML de cada slide).
- `presentación/WAM_Innovation_Comite_Julio2026.pdf` — misma información, formato de referencia.
- `ejemplos/ejemplo-video de fondo.html` — sistema de referencia para la portada con vídeo de fondo.
- `ejemplos/ejemplo-contenido.html` — sistema de referencia para slides de contenido (tarjetas, motor de slides, tipografía, navegación).
- `fonts/` — las 4 fuentes corporativas (`Inter-Regular`, `Inter-Medium`, `TiemposFine-Regular`, `TiemposFine-Italic`) en `.woff2`.
- `vídeo-portada.mp4` — vídeo de fondo para la portada (nombre real del archivo incluye tilde).

No hay ninguna imagen o captura real embebida en el pptx origen: todo el contenido visual de apoyo (mockups, tarjetas, iconos) se construye con HTML/CSS puro.

## Entregable

Un único archivo `index.html` en la raíz del proyecto, autocontenido salvo por:
- `fonts/*.woff2` (ya presentes)
- `vídeo-portada.mp4` (ya presente)
- GSAP vía CDN (`https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/gsap.min.js`, igual que en ambos ejemplos)

Sin build step. Se abre con doble clic o se sirve con cualquier servidor estático (`python3 -m http.server`).

## Sistema de diseño (tokens)

Heredado literalmente de los dos ejemplos, con una restricción explícita del cliente: **un único color de acento (rosa), sin usar los acentos secundarios azul/verde que aparecen en `ejemplo-contenido.html`** (ese ejemplo los usaba para diferenciar los tres "agentes"; este proyecto no tiene ese caso de uso y el cliente prefiere consistencia monocromática + acento único).

```css
--bg:         #080808
--text:       #ffffff
--text-muted: #555555
--accent:     #FF7EFF   /* único acento en toda la presentación */
--font-title: 'TiemposFine', Georgia, serif   /* titulares, cifras grandes, cursiva de énfasis */
--font-body:  'Inter', system-ui, sans-serif  /* cuerpo de texto */
```

Logo WAM: mismo SVG inline usado en ambos ejemplos (evita depender de un archivo de imagen externo).

## Motor de slides y navegación

Idéntico al de `ejemplo-contenido.html`:
- Contenedor base `1440×900` escalado con `transform: scale()` según el viewport, para que la presentación quepa siempre sin scroll ni recortes en el proyector del comité.
- Cada `.slide` es una capa absoluta; transición entre slides con GSAP (`xPercent` + fade, ~0.5s).
- Dots de progreso en la parte inferior (uno por slide, clicables).
- Navegación: flechas de teclado (`←`/`→`/`↑`/`↓`/espacio), botones `←`/`→` en el pie de cada slide, swipe en touch.
- Sin click-to-advance en toda la pantalla (se reserva el click para el enlace de vídeo de la slide de Pulse).
- Fuentes cargadas vía `@font-face` con `font-display: swap`; el contenido de la primera slide hace fade-in tras `document.fonts.ready`, igual que en los ejemplos.

## Slide 1 — Portada

**Tratamiento aprobado (opción "Fusión"):** vídeo de fondo (`vídeo-portada.mp4`, `autoplay muted loop playsinline`, `object-fit: cover`) con overlay oscuro (`rgba(8,8,8,.62)`) para legibilidad. Contenido anclado: logo WAM arriba, bloque de texto en el tercio inferior alineado a la izquierda, footer con metadatos.

Contenido (idéntico al pptx):
- Eyebrow: "Comité Ejecutivo · Julio 2026"
- Título (TiemposFine): "Innovación, *a toda máquina*" (la parte en cursiva/acento es "a toda máquina")
- Subtítulo: "De poner en marcha el equipo a operar como motor de la compañía: dónde está WAM Innovation hoy."
- Footer: "Enric Mora · Dirección de Innovación" (izquierda) / número de slide (derecha)

## Slide 2 — El titular

**Layout aprobado:** grid **2×2** de `stat-tile` (no en fila única), contenido de cada tarjeta **centrado**, tipografía grande y legible (`stat-num` en TiemposFine, ~48–88px según viewport; `stat-label` ~18px). Debajo del grid, un banner de "sorpresa" grande y con presencia visual (borde/fondo en acento rosa), no un aviso discreto.

Contenido:
- Section tag: "El titular" · Título: "En marcha en *todos los frentes*"
- Intro: "En pocas semanas hemos pasado de montar el equipo a tener producto, pipeline y proyecto rodando en paralelo. Esto es lo que ya está en marcha:"
- 4 cifras: **7** leads activos (antes de lo previsto) · **4** productos en producción (en septiembre) · **5** accelerators (en industrialización) · **1** nueva web (lanza en septiembre)
- Banner: "+ Y una sorpresa: **Pulse**, nuestra app en un concurso internacional de Slack."

## Slide 3 — Nueva web de innovación

`section-tag` + título ("Una casa propia para la innovación, dentro de WAM") en la mitad superior. Debajo, layout de dos columnas: a la izquierda la lista de 4 pasos tipo `setup-steps` (diseños aprobados / integrada en wam.global / desarrollo muy avanzado / lanzamiento en septiembre, cada uno con su descripción del pptx); a la derecha una tarjeta-mockup de navegador (barra de URL falsa mostrando `wam.global/innovation`, título "Innovación WAM" y botón "Diagnóstico gratuito") a modo de vista previa simulada, ya que no existe ninguna captura real.

## Slide 4 — Pipeline comercial

**Layout aprobado:** dos cards contenedoras lado a lado, cada una con un grid interno de mini-cards (patrón encontrado en el diseño original del pptx y adoptado para ambos bloques, con la misma jerarquía tipográfica y alineación en los dos para evitar inconsistencias):
- Card "Interés fuerte y temprano" (acento rosa): grid de 1 columna con 2 mini-cards — Motorland, Judaica — cada una con su nombre grande (TiemposFine) y la etiqueta "Interés muy alto".
- Card "En fase inicial" (neutro): grid de 2 columnas con 5 mini-cards — Lacer, Porcelanosa, Consum, Greenland, On Time (la última ocupa las 2 columnas para completar la fila).

Intro del pptx como texto de apoyo: "Trabajamos ya con siete cuentas, mucho más temprano de lo que esperábamos. Es la mejor señal de que la propuesta conecta."

## Slide 5 — Proyectos en curso

Grid **2×2** (4 elementos, mismo componente `card` de los ejemplos) para los 4 productos: Hub de funcionalidades, Agente de recomendación de compras, Try-on para agentes y web, Agente de ventas para Commerce Cloud — cada tarjeta numerada con su descripción del pptx. `accent-line` con el objetivo: "Objetivo: los cuatro al 100% de disponibilidad para septiembre."

## Slide 6 — Industrialización

Mismo patrón de grid 2×2 para los 4 accelerators: Sira & Diana, Enric, Enric v2, Anna — cada tarjeta con su descripción del pptx. Texto de apoyo: "Estandarizamos el código de proyectos ya probados para paquetizarlos: vendemos IP e impacto, no horas."

## Slide 7 — Observabilidad

Slide deliberadamente más ligera (menos densidad, sirve de "puente" antes de la sorpresa de Pulse): `accent-line` grande a modo de cita con el texto del pptx ("Cierra el círculo del modelo: si medimos el impacto, podemos venderlo — y demostrar valor cuenta a cuenta.") + una única tarjeta destacada "Impacto en cliente / Adopción · uso · resultado, por cuenta".

## Slide 8 — La sorpresa final: Pulse

Tarjeta-teaser grande y centrada con icono de play, enlazando a `https://www.youtube.com/watch?v=MKBM9_MWzcA` en pestaña nueva (mismo patrón de enlace externo usado para la demo de UATs en `ejemplo-contenido.html`, dado que no hay vídeo de Pulse embebido en el proyecto). Texto del pptx: "Una app que hemos creado para el concurso internacional organizado por Slack. Lo vemos mejor en vídeo."

## Slide 9 — Lo que viene (cierre)

Checklist de 4 ítems marcados con ✓ en acento rosa: Web live, 4 productos en producción, Accelerators listos, Impacto medido (cada uno con su descripción breve del pptx). Cierre de toda la presentación con la frase del pptx en TiemposFine cursiva, a mayor tamaño: "Innovación ya no es una promesa. Está rodando."

**Nota de alcance:** no se añade ninguna slide de cierre adicional tipo "Gracias" — la presentación termina en esta slide 9, tal como está en el pptx origen (decisión explícita del cliente).

## Fuera de alcance

- No se generan capturas de pantalla reales de productos o de la nueva web (el pptx origen no las incluye).
- No se instala ni depende de herramientas de conversión de PDF/PPTX; el contenido se extrajo directamente del XML del `.pptx`.
- No hay modo de presentador, notas del ponente, ni exportación a PDF.
- No se prueban breakpoints móviles exhaustivos más allá de conservar las reglas responsive ya presentes en los ejemplos (el uso previsto es proyección en el comité, no consumo móvil).
