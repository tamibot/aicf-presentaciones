# Presentaciones con el estilo del AI Content Fest 2026

Plantilla, guía de estilo y prompt para que cualquiera (o Claude) arme una presentación con la línea visual del
[AI Content Fest 2026](https://aicontentfest.com): fondo negro, celeste, letra Geist, palabra clave en recuadro
marfil y fotos en blanco y negro.

![Las láminas de la plantilla](plantilla/vistas-plantilla.jpg)

## Qué hay

| Archivo | Qué es |
|---|---|
| [`plantilla/plantilla-aicf-2026.pptx`](plantilla/plantilla-aicf-2026.pptx) | La plantilla editable: 6 láminas de guía y 23 modelos. Abre en PowerPoint y en Google Slides |
| [`plantilla/plantilla-aicf-2026.pdf`](plantilla/plantilla-aicf-2026.pdf) | La misma plantilla en PDF, para mirarla rápido |
| [`ESTILO.md`](ESTILO.md) | La guía: fondos, colores, letra, logo, imágenes, gráficos |
| [`PROMPT.md`](PROMPT.md) | El prompt para pedirle a Claude una presentación con este estilo |
| [`skill/presentacion-aicf`](skill/presentacion-aicf/SKILL.md) | Skill para Claude Code |
| [`plantilla/armar.py`](plantilla/armar.py) | El script que genera la plantilla (python-pptx), con un modelo de cada lámina |
| [`marca/`](marca) | Logo a color, blanco, negro y cobalto en PNG |

## Cómo pedírselo a Claude

En [claude.ai](https://claude.ai), adjunta `plantilla-aicf-2026.pptx` y `ESTILO.md`, y pega esto
(versión completa en [PROMPT.md](PROMPT.md)):

```text
Haz una presentación sobre [TEMA] para [PÚBLICO], de [N] minutos.
Usa el estilo visual del AI Content Fest 2026: sigue ESTILO.md y arma las láminas
duplicando los modelos de plantilla-aicf-2026.pptx (no inventes diseños nuevos).
Primero dame el índice y el texto de cada lámina, y espera mi OK antes de armar el .pptx.
```

En Claude Code: `git clone https://github.com/tamibot/aicf-presentaciones`, abre Claude en la carpeta y pídele
lo mismo; o copia `skill/presentacion-aicf` a `~/.claude/skills/`.

## Cómo usar la plantilla a mano

1. Abre `plantilla-aicf-2026.pptx` y borra las láminas 1 a 6 (son la guía).
2. Duplica el modelo que necesitas (clic derecho > Duplicar diapositiva) y cambia el texto.
3. Cambia las fotos con clic derecho > Cambiar imagen.
4. Los gráficos se editan con clic derecho > Editar datos.

La letra es [Geist](https://fonts.google.com/specimen/Geist), gratis. Si no la tienes instalada, PowerPoint
muestra otra parecida; en Google Slides ya viene.

## Las reglas en corto

- Fondo negro `#050505`; celeste `#43CBED` solo en portada, separadores, pregunta y cierre.
- Letra marfil `#FFF7E7` sobre negro, cobalto `#1010CE` sobre celeste. Una sola tinta.
- Títulos en Geist ExtraBold con punto final y una palabra clave en recuadro marfil.
- Lima, rosa y naranja solo en etiquetas chicas con letra negra.
- Logo a color solo sobre celeste.
- Fotos en blanco y negro; a color solo tu ejemplo, con marco celeste.
- Sin degradados, sombras ni esquinas redondeadas.

---

El logo y la marca son del AI Content Fest 2026: úsalos para presentaciones del fest o que hablen de él.
Las imágenes de ejemplo de `plantilla/assets/ejemplos` son simulaciones hechas con IA.
Los logos de herramientas son de sus dueños (vía Simple Icons).
