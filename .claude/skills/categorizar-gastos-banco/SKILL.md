---
name: categorizar-gastos-banco
description: Procesa un extracto bancario (CSV o Excel de BBVA, Kutxabank, Revolut, B100 u otro banco), lo categoriza contra el histórico de gastos de la usuaria, genera un Excel de revisión y, cuando ella lo confirma, envía las filas a su Google Sheet sin duplicar. Actívala SIEMPRE que la usuaria mencione un extracto, movimientos del banco, "categorizar mis gastos", subir o procesar gastos, BBVA, Kutxabank, Revolut o B100.
---

# Del extracto a la hoja

Los scripts hacen lo mecánico. Tú solo resuelves las dudas y hablas con ella.
**No abras el extracto, el histórico ni el Excel, ni escribas código para
procesarlos**: trabaja con lo que imprimen los scripts. Si uno falla con un
banco nuevo, mira solo las primeras 5 líneas del extracto y arregla el script.

`S=.claude/skills/categorizar-gastos-banco/scripts` (desde la raíz del repo).

## 1. Preparar

Pide en un solo mensaje lo que falte: ruta del extracto, desde qué fecha (no la
deduzcas), qué cuenta (`revolut-viboras`, `revolut-conjunta`, `bbva-viboras`,
`kutxabank-viboras`, `…-marin`) y si hubo algún viaje en esas fechas.

```bash
python3 $S/extracto.py preparar <extracto> --cuenta <cuenta> --desde DD/MM/AAAA \
  [--viaje "Grecia:20/11/2026:27/11/2026"]
```

Lee el histórico de la hoja si hay `script_url` en `skills-data/config.json` y
la clave en `GASTOS_CLAVE` (la define ella; no la escribas en ningún archivo).
Si no, usa `skills-data/historico-gastos.csv`: la primera línea de la salida
dice cuál usó, y si es un CSV antiguo avísala.

## 2. Resolver dudas

Enseña las dudas en una tabla corta, cada una con tu propuesta. Propón tú la
categoría de comercios que reconozcas por el nombre; usa solo categorías que ya
existan: Compra, Ocio gastronómico, Casa, Transporte, Regalo, Viaje, Ropa,
Health, Deporte, Nomina, Bizum, Suscripciones, Proyectos, Compra Casa, Cultura,
Gato, Donacion. Menciona los excluidos en una línea (cuántos y por qué) y
enseña solo los que sean discutibles.

Con sus respuestas, una sola llamada:

```bash
python3 $S/extracto.py decidir '{"D1": {"ok": true}, "D2": {"Category": "Deporte"},
  "D3": {"excluir": true}, "E4": {"incluir": true}}'
```

`ok` acepta la propuesta. Incluye solo lo que ella haya confirmado: se guarda
como regla en `skills-data/reglas.json` y no se vuelve a preguntar. Campos:
`Category`, `Subcategory`, `Common` (`Sí`/`No`), `Quien se beneficia`
(`Marin`, `Viboras`, `Marin;Viboras`), `Income/expense`.

## 3. Enviar

Puede revisar el Excel antes. **Envía solo cuando ella lo confirme.**

```bash
python3 $S/send_to_sheets.py <revision.xlsx> <script_url>
python3 $S/extracto.py aprender <revision.xlsx>   # guarda lo que corrigió a mano
```

Con `--simular` no se escribe nada. Di cuántas filas se escribieron y enseña las
omitidas por estar ya en la hoja (misma fecha, pagador e importe): si la
descripción no cuadra puede ser otro gasto y habría que añadirlo a mano. Si da
timeout, repite sin miedo: no duplica. Si da error, muestra el mensaje.

El repositorio es público: nunca subas `skills-data/`, `revisiones/`, la URL ni
la clave.
