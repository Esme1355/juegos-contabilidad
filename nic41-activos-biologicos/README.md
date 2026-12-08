# Cosecha de Valor – Juego interactivo NIC 41 · NIC 16 · NIIF 13

Excel interactivo para la sesión de activos biológicos y plantaciones (cerezos, almendros, durazneros y naranjos).

- `out/NIC41_Cosecha_de_Valor_Participantes.xlsx` – versión para participantes (respuestas en blanco y clave oculta).
- `out/NIC41_Cosecha_de_Valor_DOCENTE.xlsx` – versión para el relator (respuestas cargadas y clave visible).
- `build_nic41.py` – script que regenera ambos archivos: `python build_nic41.py out`.

Los datos del caso (Agrícola Los Aromos SpA) son ficticios y se pueden editar en la hoja `Datos_Fundo` (texto azul).
Las hojas están protegidas sin contraseña (Revisar → Desproteger hoja).

## Sumarias contables (NIC 16 / 36 / 12 / 23 / 41)

- `out/NIC16_NIC41_Sumarias_Contables_ALUMNO.xlsx` – 26 sumarias en blanco (datos → cálculos → asientos → fundamento).
- `out/NIC16_NIC41_Sumarias_Contables_DOCENTE.xlsx` – las mismas sumarias resueltas, con la Clave visible.
- `build_sumarias.py` – regenera ambos archivos: `python build_sumarias.py out`.
- `out/NIC16_NIC41_Sumarias_DOCENTE_PRESENTACION.xlsx` – solución del docente **sin protección** para proyectar en clase:
  las respuestas están escritas en el mismo color amarillo/crema del fondo (y los ✔/✘ en blanco). Para revelar una
  respuesta, selecciona la celda → Inicio → Color de fuente → Negro. Ojo: la barra de fórmulas muestra el contenido de
  la celda seleccionada, así que selecciona solo cuando quieras revelar.

## Guía PowerPoint de las sumarias

- `out/NIC16_NIC41_Sumarias_Guia_DOCENTE.pptx` – 87 láminas: 3 por sumaria (El caso · Piensa antes de calcular ·
  Arma el asiento), con divisores por bloque. La solución completa (cálculos, asientos y fundamento) está en las
  **notas del orador** (visible solo en la Vista del moderador).
- `out/NIC16_NIC41_Sumarias_Guia_ALUMNO.pptx` – la misma guía sin notas, para compartir con los alumnos.
- Regenerar: `python build_sumarias.py out`, recalcular el DOCENTE con LibreOffice,
  `python export_ppt_data.py out/NIC16_NIC41_Sumarias_Contables_DOCENTE.xlsx sumarias.json` y
  `node build_ppt.js sumarias.json out/<archivo>.pptx [--sin-notas]` (requiere `pptxgenjs`).
