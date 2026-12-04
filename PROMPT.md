# Prompt para pedirle a Claude una presentación con este estilo

Copia el texto de abajo, cambia lo que está entre corchetes y pégalo en Claude.

- **En claude.ai:** adjunta `plantilla/plantilla-aicf-2026.pptx` y `ESTILO.md` (descárgalos de este repositorio).
- **En Claude Code:** clona el repo (`git clone https://github.com/tamibot/aicf-presentaciones`) y abre Claude ahí; o copia la carpeta `skill/presentacion-aicf` a `~/.claude/skills/`.

---

```text
Haz una presentación sobre [TEMA] para [PÚBLICO], de [N] minutos (unas [N] láminas).

Usa el estilo visual del AI Content Fest 2026:
- Guía de estilo: ESTILO.md
- Plantilla: plantilla/plantilla-aicf-2026.pptx
Las dos están en https://github.com/tamibot/aicf-presentaciones (o adjuntas).

Reglas que no se negocian:
1. 16:9. Fondo negro #050505; el celeste #43CBED solo para portada, separadores, pregunta al público y cierre.
2. Una sola tinta de letra: marfil #FFF7E7 sobre negro, cobalto #1010CE sobre celeste.
3. Letra Geist. Títulos en ExtraBold, apretados, con punto final y UNA palabra clave en recuadro marfil con letra negra.
   Texto de apoyo de 20 a 24 pt; nada menor a 18 pt en el contenido.
4. Etiquetas chicas en mayúsculas sobre lima #B6F52C, rosa #FF278C o naranja #FF642F, con letra negra.
   Esos tres colores nunca van como color de letra.
5. Logo a color solo sobre celeste; sobre negro, el logo blanco. En portada y cierre, con la bajada
   «Evento de contenido con IA» al costado.
6. Fotos en blanco y negro. A color solo si la imagen es el ejemplo de lo que hiciste, con marco celeste.
   Texto sobre foto, en una franja negra.
7. Gráficos: el dato que importa en celeste y el resto en gris #3A3A40, sin eje ni leyenda, número sobre la barra.
8. Logos de herramientas e íconos en una sola tinta (marfil sobre negro), a la misma altura.
9. Sin degradados, sin sombras, sin esquinas redondeadas. Una idea por lámina.

Cómo trabajar:
- Primero dame el índice y el texto de cada lámina (título, apoyo y qué imagen va) y espera mi OK.
- Con el OK, arma el .pptx editable a partir de los modelos de la plantilla (duplica el modelo que corresponde;
  no inventes diseños nuevos) y borra las láminas de guía (1 a 6).
- Al final, revisa cada lámina: nada encimado, nada fuera del margen, títulos de máximo dos líneas.
```
