---
name: presentacion-aicf
description: Arma presentaciones .pptx con el estilo visual del AI Content Fest 2026 (fondo negro, celeste, Geist, palabra clave en recuadro marfil, fotos en blanco y negro). Usar cuando pidan una presentación, láminas, deck o charla «con el estilo del AI Content Fest» o «del AICF».
---

# Presentación con el estilo del AI Content Fest 2026

1. Lee `ESTILO.md` en la raíz de este repositorio: manda sobre cualquier otra preferencia de diseño.
2. Pide o propone el índice y el texto de cada lámina (título con punto final y una palabra clave entre [corchetes],
   texto de apoyo, qué imagen va). Espera el OK antes de armar.
3. Arma el .pptx con python-pptx tomando `plantilla/armar.py` como referencia: tiene las funciones `titulo`,
   `texto` (los [corchetes] salen en recuadro marfil), `chip`, `foto`, `firma`, `pie`, `barras` y un modelo de
   cada tipo de lámina. Los recursos (logos, íconos, logos de herramientas) están en `plantilla/assets/`.
   - Copia el modelo que corresponde a cada lámina; no inventes diseños nuevos.
   - No incluyas las láminas de guía (1 a 6).
   - Fotos de personas y lugares en blanco y negro; a color solo el ejemplo del trabajo, con marco celeste.
4. Revisa cada lámina como imagen (exporta a PNG o PDF y mira miniaturas): nada encimado, nada fuera de los
   márgenes de 0,9 in, títulos de máximo dos líneas, letra mínima 18 pt en el contenido.
5. Entrega el .pptx y una hoja con las miniaturas.
