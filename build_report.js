const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, AlignmentType, BorderStyle, ShadingType, ImageRun, Spacing
} = require("docx");

const GRIS = "F2F2F2";

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 160, ...opts.spacing },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, italics: opts.italics || false, bold: opts.bold || false, size: opts.size || 22 })],
  });
}

function h(text, level) {
  return new Paragraph({ heading: level, spacing: { before: 300, after: 160 }, children: [new TextRun({ text })] });
}

function cell(text, opts = {}) {
  return new TableCell({
    width: { size: opts.width || 2000, type: WidthType.DXA },
    shading: opts.header ? { type: ShadingType.CLEAR, fill: GRIS } : undefined,
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text, bold: !!opts.header, size: 20 })],
    })],
  });
}

function tabla(headers, rows, widths) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ children: headers.map((htxt, i) => cell(htxt, { header: true, width: widths[i] })) }),
      ...rows.map(r => new TableRow({ children: r.map((c, i) => cell(c, { width: widths[i] })) })),
    ],
  });
}

function imagenFig(path, width, height, caption) {
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 60 },
      children: [new ImageRun({ type: "png", data: fs.readFileSync(path), transformation: { width, height } })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [new TextRun({ text: caption, italics: true, size: 18 })],
    }),
  ];
}

const doc = new Document({
  sections: [{
    properties: {},
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
        children: [new TextRun({ text: "Universidad Nacional de Colombia – Bogotá", bold: true, size: 22 })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
        children: [new TextRun({ text: "Departamento de Ingeniería Civil y Agrícola – Dinámica 2015948 (2026-1S)", size: 20 })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
        children: [new TextRun({ text: "Proyecto de Análisis Dinámico I-2026 – Grupo 3 (Pasto)", size: 20 })] }),

      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 },
        children: [new TextRun({ text: "ANÁLISIS DE RESULTADOS – MODELO DE MÚLTIPLES GRADOS DE LIBERTAD", bold: true, size: 28 })] }),

      h("1. Introducción", HeadingLevel.HEADING_1),
      p("En este documento se presenta el análisis de los resultados obtenidos para el modelo de múltiples grados de libertad (MGDL) de la estructura de 3 niveles asignada al Grupo 3 (ciudad de Pasto, perfil de suelo D, grupo de importancia IV). Se discuten las propiedades dinámicas obtenidas del modelo teórico, la respuesta ante las excitaciones sísmicas solicitadas por el enunciado, y la comparación entre los resultados teóricos y los datos experimentales extraídos mediante seguimiento de video (Tracker) sobre el modelo físico de 3 niveles."),

      h("2. Propiedades dinámicas del sistema", HeadingLevel.HEADING_1),
      p("La rigidez de entrepiso se calculó por el método simplificado (vigas infinitamente rígidas, columnas empotradas en ambos extremos), obteniéndose una rigidez de columna k_col = 19 531.25 kN/m y, considerando las 4 columnas del entrepiso en paralelo, una rigidez de entrepiso de k = 78 125 kN/m, igual para los 3 niveles ya que se asumió la misma sección (a = 50 cm) y la misma altura de entrepiso (b = 4 m) en todo el edificio. La masa concentrada por nivel es de 10 Ton, tal como se indica en la tabla de parámetros del proyecto."),
      p("Resolviendo el problema de valores propios det([K] − ω²[M]) = 0 se obtuvieron las siguientes frecuencias y periodos naturales:"),

      tabla(
        ["Modo", "ωᵢ [rad/s]", "fᵢ [Hz]", "Tᵢ [s]"],
        [
          ["1", "39.34", "6.26", "0.1597"],
          ["2", "110.22", "17.54", "0.0570"],
          ["3", "159.27", "25.35", "0.0394"],
        ],
        [1600, 2600, 2600, 2600]
      ),

      p("Se observa que las frecuencias crecen muy rápidamente entre modo y modo (aproximadamente 2.8 y 1.4 veces respectivamente), lo cual es típico de un edificio de entrepisos idénticos con columnas relativamente rígidas frente a la masa concentrada. Vale la pena comparar este resultado con el sistema de 1GDL analizado previamente: al usar la misma rigidez de entrepiso y la misma masa de 10 Ton en un sistema de un solo grado de libertad, se obtiene ωₙ = 88.39 rad/s (Tₙ = 0.0711 s), un valor que no coincide con ninguno de los 3 modos reales de la estructura, sino que queda ubicado entre el modo 2 y el modo 3. Esto evidencia que el modelo de 1GDL, aunque útil como aproximación inicial, no logra representar el comportamiento dinámico real de una estructura de varios niveles, ya que la respuesta real es una combinación de los 3 modos y no puede resumirse en un único grado de libertad equivalente."),

      new Paragraph({ spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED, children: [
        new TextRun({ text: "Las formas modales normalizadas (respecto al nivel superior o al nivel 1, según convenga) se resumen en la siguiente tabla:", size: 22 }),
      ]}),

      tabla(
        ["Nivel", "Modo 1", "Modo 2", "Modo 3"],
        [
          ["1", "0.445", "1.000", "1.000"],
          ["2", "0.802", "0.445", "-1.247"],
          ["3", "1.000", "-0.802", "0.555"],
        ],
        [1600, 2600, 2600, 2600]
      ),

      p("El modo 1 no presenta cambios de signo: todos los niveles se desplazan en la misma dirección, y la amplitud crece con la altura, como es esperable en el modo fundamental. El modo 2 presenta un único cambio de signo entre el nivel 2 y el nivel 3, es decir, un punto de inflexión, mientras que el modo 3 presenta dos cambios de signo (entre el nivel 1-2 y el nivel 2-3), es decir, dos puntos de inflexión. Este comportamiento coincide exactamente con lo indicado en el enunciado del proyecto, lo cual es una primera validación cualitativa de que las matrices [M] y [K] fueron ensambladas correctamente."),

      h("3. Respuesta ante la excitación sísmica senoidal (numeral 2.1)", HeadingLevel.HEADING_1),
      p("Para el análisis cronológico se utilizó Sa(T1) = 0.4061 g (T1 = 0.1597 s), obtenido del espectro de la NSR-10 para Pasto, perfil D, grupo de importancia IV. Se aplicó una aceleración senoidal Üg = Sa(T1)·g·sen(Ωt) durante 10 s, seguida de vibración libre hasta completar los 20 s de análisis, para las 3 frecuencias de interés (Ω ≈ ω1, ω2, ω3). Los desplazamientos máximos obtenidos con un amortiguamiento clásico de Rayleigh calibrado al 5% en los modos 1 y 3 (con el modo 2 quedando cercano, en 4.2%) se resumen a continuación:"),

      tabla(
        ["Caso", "u1_max [m]", "u2_max [m]", "u3_max [m]", "V rigidez [kN]", "V inercia [kN]"],
        [
          ["Ω = ω1", "0.0140", "0.0252", "0.0314", "1092.8", "1093.0"],
          ["Ω = ω2", "0.00146", "0.00134", "0.00192", "114.2", "177.2"],
          ["Ω = ω3", "0.00051", "0.00078", "0.00092", "39.7", "156.5"],
        ],
        [1400, 1700, 1700, 1700, 1750, 1750]
      ),

      p("El caso Ω = ω1 (resonancia con el modo fundamental) genera, por mucho, la mayor respuesta de toda la estructura, con desplazamientos hasta 15-30 veces mayores que en los otros dos casos. Esto es coherente con la teoría: el modo 1 concentra la mayor parte de la masa participante (es el modo con mayor \"masa modal efectiva\"), por lo que es el que más energía recibe de una excitación de base y el que gobierna la respuesta sísmica real de la mayoría de edificaciones."),
      p("Un resultado interesante es que, aunque los desplazamientos del caso Ω = ω3 son los más pequeños de los tres, la fuerza inercial máxima (156.5 kN) es proporcionalmente mucho más grande frente a la fuerza de rigidez (39.7 kN) que en el caso Ω = ω1, donde ambas fuerzas son prácticamente iguales. Esto se explica porque la fuerza inercial depende de la aceleración, que a su vez crece con el cuadrado de la frecuencia (a = −Ω²u aproximadamente); entonces, aunque el desplazamiento en el modo 3 sea pequeño, la aceleración asociada no lo es. Esto es importante para el diseño porque muestra que ignorar los modos altos únicamente porque generan poco desplazamiento puede ser un error si se está evaluando fuerzas o cortantes."),

      h("4. Validación experimental (video-tracking)", HeadingLevel.HEADING_1),
      p("Utilizando el modelo físico de 3 niveles y el generador de ondas PASCO, se repitió la excitación senoidal para las 3 frecuencias de interés (2 ensayos por frecuencia), y se extrajeron los desplazamientos máximos de cada nivel mediante Tracker, a partir del video grabado con el papel milimetrado de fondo. La comparación entre los desplazamientos teóricos (con ζ = 5%) y los promedios experimentales de los 2 ensayos por caso se muestra en las siguientes figuras y en la tabla resumen:"),

      ...imagenFig("/home/claude/fig11_w1.png", 5000000, 4300000, "Figura 11. Comparación teórico vs. experimental — Ω ≈ ω1 (modo 1)"),
      ...imagenFig("/home/claude/fig12_w2.png", 5000000, 4300000, "Figura 12. Comparación teórico vs. experimental — Ω ≈ ω2 (modo 2)"),
      ...imagenFig("/mnt/user-data/uploads/1784602105098_image.png", 5000000, 4550000, "Figura 13. Comparación teórico vs. experimental — Ω ≈ ω3 (modo 3)"),

      tabla(
        ["Caso", "Nivel", "u_teórico [m]", "u_experimental [m]", "Error [%]"],
        [
          ["Ω=ω1", "1 / 2 / 3", "0.0140 / 0.0252 / 0.0314", "0.0319 / 0.0529 / 0.0546", "-56 / -52 / -42"],
          ["Ω=ω2", "1 / 2 / 3", "0.00146 / 0.00134 / 0.00192", "0.0186 / 0.00614 / 0.01148", "-92 / -78 / -83"],
          ["Ω=ω3", "1 / 2 / 3", "0.00051 / 0.00078 / 0.00092", "0.00418 / 0.00446 / 0.00705", "-88 / -83 / -87"],
        ],
        [1300, 1300, 2700, 2700, 1600]
      ),

      p("En los 3 casos el desplazamiento experimental es sistemáticamente mayor que el teórico, y esta diferencia se acentúa notoriamente en los modos 2 y 3, donde el error relativo supera el 80%, frente a un 42%-56% en el modo 1. Esta tendencia (error creciente con la frecuencia del modo) es la observación más importante de esta sección, y se analiza a continuación."),

      h("5. Discusión de las diferencias teórico-experimentales", HeadingLevel.HEADING_1),
      p("La diferencia entre los valores teóricos y experimentales, sobre todo en los modos 2 y 3, no puede atribuirse a un único factor. A continuación se listan las causas que consideramos más relevantes, ordenadas de mayor a menor probabilidad de ser la causa dominante:"),

      p("a) Limitación de la cámara frente a las frecuencias altas. El modo 3 vibra a 25.3 Hz, es decir, un ciclo completo cada ~40 ms. Una cámara estándar grabando a 30 o 60 fps captura, en el mejor de los casos, apenas 1 a 2.4 cuadros por ciclo, muy por debajo de lo necesario para reconstruir la oscilación real (idealmente se necesitarían 10 o más cuadros por ciclo). Esto produce un fenómeno de aliasing (submuestreo), similar al de las ruedas de un carro que parecen girar al revés en video, y puede alterar por completo la amplitud aparente medida por Tracker sin que corresponda al movimiento real de la estructura. Esta es, con alta probabilidad, la causa principal del error tan grande en los modos 2 y 3, que vibran a frecuencias mucho más altas que el modo 1.", {}),
      p("b) Forma de excitación del generador de ondas. El enunciado exige que la aceleración de entrada sea la misma, Sa(T1)·g, en los 3 ensayos. Sin embargo, muchos generadores de ondas (como el PASCO) controlan la amplitud de desplazamiento de la base, no la aceleración. Como la aceleración se relaciona con el desplazamiento de la base mediante Üg = Ω²·ug, si la amplitud de desplazamiento configurada en el generador fue la misma para las 3 frecuencias, la aceleración real de entrada en el caso Ω=ω3 habría sido mucho mayor que Sa(T1)·g (por el factor Ω² ), lo cual generaría una respuesta mucho más grande que la esperada teóricamente, exactamente como se observa en los datos.", {}),
      p("c) Amortiguamiento real distinto entre modos. En el modelo teórico se asumió un amortiguamiento de Rayleigh calibrado para dar 5% en los modos 1 y 3 (con el modo 2 muy cercano). En la práctica, la disipación de energía en las conexiones y en la fricción entre elementos del modelo físico no necesariamente sigue esa distribución; es común que los modos más altos tengan menor amortiguamiento real de lo asumido, lo que amplificaría más la respuesta real cerca de la resonancia de lo que predice el modelo.", {}),
      p("d) Idealización de \"vigas infinitamente rígidas\". El método simplificado supone que las vigas de piso no se deforman, por lo que toda la flexibilidad de la estructura proviene únicamente de las columnas. En la realidad, ni las vigas ni las conexiones son perfectamente rígidas, y esta flexibilidad adicional afecta más a los modos altos que al modo fundamental, pudiendo modificar tanto la frecuencia real de esos modos como su forma, lo que dificulta comparar directamente amplitudes teóricas y experimentales en el modo 3.", {}),

      p("En conclusión, consideramos que la causa dominante del error es la limitación de fps de la cámara frente a la alta frecuencia de los modos 2 y 3 (aliasing), posiblemente combinada con una configuración del generador de ondas por amplitud de desplazamiento en lugar de aceleración. El modo 1, al vibrar a una frecuencia mucho más baja (6.26 Hz) y más fácil de registrar en video, presenta un error considerablemente menor, lo que refuerza esta hipótesis."),

      h("6. Conclusiones", HeadingLevel.HEADING_1),
      p("1. La estructura de 3 niveles del Grupo 3 presenta 3 modos de vibración claramente diferenciados (6.26, 17.54 y 25.35 Hz), cuyas formas modales coinciden exactamente con el patrón esperado (0, 1 y 2 puntos de inflexión respectivamente), lo que valida el ensamblaje correcto de las matrices [M] y [K]."),
      p("2. El modelo de 1 grado de libertad analizado previamente no es representativo de ningún modo real de la estructura completa; su periodo (0.0711 s) queda entre el modo 2 y el modo 3, evidenciando la necesidad del análisis MGDL para capturar correctamente el comportamiento dinámico."),
      p("3. Ante la excitación senoidal, el caso de resonancia con el modo fundamental (Ω=ω1) domina ampliamente la respuesta en desplazamientos, mientras que los modos altos, aunque generan menores desplazamientos, producen fuerzas inerciales proporcionalmente más importantes debido a la mayor aceleración asociada a su alta frecuencia."),
      p("4. La comparación con los datos experimentales de Tracker muestra que el modelo teórico subestima sistemáticamente la amplitud real, con errores crecientes desde el modo 1 (42%-56%) hasta los modos 2 y 3 (78%-92%). Esta tendencia sugiere que la causa principal no es un error aleatorio de medición, sino una limitación sistemática relacionada con la frecuencia de la excitación, probablemente la tasa de cuadros por segundo de la cámara utilizada para el registro de video."),
      p("5. Para futuros ensayos, se recomienda grabar en modo de cámara lenta (mínimo 120-240 fps) cuando se busquen excitar modos por encima de los 15-20 Hz, y verificar si el generador de ondas controla amplitud de desplazamiento o de aceleración, para asegurar que la señal de entrada real coincida con la teóricamente asumida."),
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/home/claude/Analisis_Resultados_MGDL_Grupo3.docx", buf);
  console.log("OK");
});
