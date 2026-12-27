# Apps Script de la hoja de gastos

`EscribirLote.gs` recibe los extractos que envía la skill
`categorizar-gastos-banco` y los añade a la pestaña `Gastos` sin duplicar filas.

Este repositorio es público: no subas aquí la URL del despliegue, el ID de la
hoja ni la clave de acceso.

`proteger-acceso.gs` comprueba la clave de acceso antes de leer o escribir.
Instálalo primero, con los pasos de su cabecera.

## Instalar `EscribirLote.gs`

1. En la hoja de cálculo, abre **Extensiones → Apps Script**.
2. Crea un archivo de secuencia de comandos llamado `EscribirLote` y pega
   `EscribirLote.gs`. No borres el resto del código, que es el de la app.
3. Elige la función `probarEnvioDoble` y pulsa **Ejecutar**. Crea una hoja de
   prueba aparte, envía dos veces el mismo lote y debe escribir `CORRECTO` en
   el registro. No toca la hoja real.
4. `EscribirLote.gs` no publica nada por sí solo: define `doPostGastos_(e)`, y
   quien la llama es el `doPost` de `proteger-acceso.gs`. Si el
   proyecto ya tiene un `doPostGastos_` o atiende `write_batch` en otro sitio,
   quédate solo con esta versión.
5. En **Implementar → Gestionar implementaciones**, edita la que ya existe y
   elige **Nueva versión**. Así se mantiene la misma URL.

## Cómo evita duplicados

Un movimiento ya está en la hoja si coinciden fecha, quién paga e importe. La
categoría y la descripción no cuentan, porque se corrigen a mano. Los
movimientos iguales se cuentan: dos cafés del mismo precio el mismo día entran
los dos, y al repetir el envío no entra ninguno más.

Dos límites que conviene conocer: un gasto apuntado a mano con otra fecha que la
del banco se añadirá otra vez, y un gasto distinto que coincida en día, pagador
e importe con uno ya apuntado se omitirá. Los omitidos siempre se listan.

## Probar en local

```bash
python3 tests/test_envio_extractos.py
```

Necesita Node, `openpyxl` y `requests`. Usa una hoja simulada en memoria.
