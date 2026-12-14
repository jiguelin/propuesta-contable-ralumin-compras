# Compras Ralumin

App de compras **solo para RALUMIN E.I.R.L.** (RUC 20602768440). Recibe los XML de compras del mes, los reparte en los
mismos grupos que los archivadores físicos y entrega **un Excel por bloque**, listo para importar en Contasis
(plantilla "Formato Registro de Compras – NewContaSis", 50 columnas A–AX).

Se trabaja **por bloques**: buscar → seleccionar → crear bloque → descargar → importar → confirmar.
Lo que ya se contabilizó desaparece de la propuesta, así cada bloque se revisa solo y un error queda acotado a ese bloque.

```
XML ─▶ lector UBL ─▶ excluir (bancos, otro mes, detracción sin constancia, ya en el Diario)
    ─▶ grupo (moneda × forma de pago × costumbre del proveedor) ─▶ cuenta de gasto (reglas Ralumin → memoria del Diario → plan → IA)
    ─▶ cuenta de pago (1011 / 104xxx / 4212) ─▶ retención (regla de los S/ 700 y exclusiones SUNAT) ─▶ glosa estilo Ralumin
    ─▶ bloque ─▶ Excel Contasis + Excel de revisión (AJUSTES DE PAGO, REPARTO 60-40, PAGOS AGRUPADOS, PROVEEDORES NUEVOS…)
```

Basado en el motor de [Propuesta Contable de Compras](https://github.com/jiguelin/propuesta-contable-compras) v0.3.4
(copiado, no compartido: un cambio en un app no rompe el otro).

## Cómo se usa (cada mes)

1. **Barra lateral → Actualizar maestros:** subir el **Diario** de compras exportado de Contasis (acumulado) y el
   **PDF de tipo de cambio SUNAT** del mes. Si alguien creó o cambió cuentas, subir también el **plan de cuentas**;
   si hay proveedores nuevos, las **entidades**. Opcional: padrones SUNAT (buenos contribuyentes, agentes de retención y de percepción).
2. **1 · Cargar:** subir los XML del mes (sueltos o ZIP; se puede en varias tandas) **o el Excel de comprobantes**, o los dos.
   Opcional: los comprobantes de retención que emite Ralumin (XML/ZIP **o el Excel de SUNAT**, ver abajo) y las constancias de detracción.
3. **2 · Propuesta:** elegir un grupo o **buscar** (RUC, proveedor, serie-número, importe, ítem). Corregir en la tabla
   la cuenta de gasto, la cuenta de pago, la retención o la **comisión bancaria**. Seleccionar y **Crear bloque**.
4. **3 · Bloques:** descargar el Excel del bloque, importarlo en Contasis y confirmar: con el botón o subiendo el Diario
   actualizado (el app marca solo lo que ya entró). Si algo falló: **Devolver a pendiente**.

Semáforo: 🟢 listo · 🟡 revisar · 🔴 no deja crear el bloque hasta corregirlo. La columna **Por qué** dice el motivo.
- 🟡 pasa a 🟢 al marcar **Revisado** (lo vi con el documento) o al **editar la fila** (cuenta, pago, grupo, retención, glosa…):
  el aviso queda como nota con ✓.
- 🔴 solo se va corrigiendo la causa (cuenta que no existe o con subcuentas, falta TC, retención al crédito, 4212 al contado…).
- **Cuenta gasto** y **Cuenta pago** se eligen de la lista del plan: clic en la celda, escribir el código o parte del nombre y elegir.

**La selección es lo que se ve en la tabla:** al cambiar de grupo, buscar o filtrar, las filas que quedan fuera se desmarcan. El contador dice «Seleccionadas: N de M en la tabla» y el bloque se crea solo con esas N.

## Sin XML: el Excel de comprobantes

Cuando no se pueden descargar los XML, se sube un Excel con el **mismo orden de columnas que la plantilla de Contasis** (A–AX),
con las cuentas vacías. Reglas de lectura:

- Importes J–S **en soles**. Si la columna **AC** tiene un monto, el comprobante es **en dólares** y **W** trae su tipo de cambio
  (en soles AC viene vacío y W = 1).
- **En dólares, el Excel del bloque lleva J–S en soles, W = TC y AC = total en US$.** Contasis lee J–S en soles y saca
  los US$ dividiendo entre W (con J–S en US$ registró US$ 242.43 por una base de US$ 833.00 = 833.00 / 3.436).
- No trae ítems, glosa ni forma de pago: la cuenta de gasto sale del **historial del proveedor** (Diario) y, si no tiene,
  de su nombre (queda para revisar); el crédito, del vencimiento (AD posterior a la emisión) o de que al proveedor se le
  registraba con 4212. La glosa sale del concepto de la cuenta o de la que tuvo el proveedor en el Diario.
- Tipos 50, 52, 53, 54 (DUA, courier, liquidaciones de Aduanas) → excluidos: van en el subdiario 19.
- Si falta el PDF de TC SUNAT, se usa el TC que el Excel trae en sus comprobantes en dólares de esa fecha.
- XML y Excel pueden convivir en el mismo mes: si un comprobante llega por las dos vías, **manda el XML**.
- Columna **Origen** (XML / Excel) en la tabla. Marcar **Revisado** confirma una cuenta de baja confianza después de ver el documento.

Comprobantes de **meses anteriores** que no están en el Diario quedan pendientes con aviso (se registran en el mes de trabajo);
los de meses posteriores se excluyen.

## Retenciones sin XML: el Excel de SUNAT

Si no se tiene el XML de los comprobantes de retención, se sube el Excel **"Consulta de Comprobantes Emitidos/Recibidos"**
de SUNAT (`.xls` o `.xlsx`) en **1 · Cargar → Comprobantes de retención**. El app lee cada comprobante (N°, fecha, proveedor,
importe retenido, estado) y sus facturas, y las cruza con las compras cargadas del mes por **RUC del proveedor + serie-número**
(sin importar los ceros a la izquierda):

- Si hay match, la compra queda con la retención marcada, el **importe del comprobante**, su serie-número y la fecha de pago
  (= fecha del comprobante de retención).
- En dólares manda el importe en soles del comprobante (SUNAT usa el TC del día de pago): una diferencia pequeña con el 3 %
  al TC de la emisión no es error.
- Si la compra está al crédito pero el comprobante muestra que se pagó el mismo día, el app avisa que parece contado.
- Las facturas de meses anteriores (pagos de deudas ya registradas) se listan aparte: su retención va en el asiento de pago.
- Los comprobantes anulados o revertidos no se aplican. Subir el mismo Excel dos veces no duplica nada.

## Reglas de Ralumin (en `ralumin/config.py`)

| Tema | Regla |
|---|---|
| Grupos | Caja chica (1011) · Caja chica Calle 23 (1011) · Soles contado (104103) · Soles contado Calle 23 (104103) · Dólares contado (104102) · Dólares crédito (4212) · Dólares 60–120 días (4212) · Soles crédito (4212) |
| Contado | Siempre directo a la cuenta 10 con su divisionaria; **nunca 4212** (la 4212 solo para crédito). |
| Calle 23 | Mismas cuentas: 1011 en efectivo o la 104 del banco. Los grupos de Calle 23 solo siguen el orden del archivador. |
| Peajes | Una sola cuenta: **6315095**, sin reparto (la 6315094 del historial se propone como 6315095). |
| Reparto 60/40 | Suministros, combustible, telefonía y demás cuentas 094/095: se importa 100 % en la 094 y la hoja REPARTO 60-40 dice cómo partirla (hasta validar la prueba T3). |
| Retención | Ralumin es agente de retención: se marca sola (3 % del total) si la suma del mismo proveedor pagada en la misma fecha supera S/ 700, salvo exclusiones SUNAT (exonerada/inafecta, buen contribuyente, agente de retención o de percepción, detracción, boletas, recibos de luz/agua, liquidaciones de compra). |
| Comisión bancaria | Se escribe el monto en la celda **Comisión** de cada fila (o en varias con la acción «Poner comisión»); queda guardado. Solo con cuenta 104. |
| Ajustes de pago | Las filas con retención o comisión van al final del Excel del bloque; la hoja AJUSTES DE PAGO dice qué agregar en cada asiento: 6391094 al Debe, 401141 al Haber y el monto final de la cuenta 10 (= total − retención + comisión). |
| Tipo de cambio | TC venta SUNAT de la fecha de emisión (PDF del mes); si falta, no se puede crear el bloque. |
| 6399 | Nunca se propone (SUNAT solo reconoce 6391 y 6392 en la 639). |
| Detracción | Sin constancia de depósito no entra al Excel. |

## Datos

- `datos/plan_cuentas.xlsx` y `datos/entidades.xlsx`: maestros de Ralumin. Se actualizan desde el app.
- El **Diario no se guarda en el repositorio**: se sube cada mes desde el app y queda en el almacén.
- Almacén: **Postgres** si hay `DATABASE_URL` en los secrets (necesario en Streamlit Cloud: su disco se borra al reiniciar
  o actualizar); si no, SQLite local (`datos/ralumin.db`). Al pie de la página dice cuál se está usando.
  En la barra lateral se puede descargar y restaurar un respaldo JSON de la sesión.
- Con Postgres, el app guarda en memoria lo que ya leyó y reutiliza una sola conexión (se reconecta sola si la base se
  apagó por falta de uso), así un clic no vuelve a bajar el Diario ni el plan desde internet.
- Arriba de la barra lateral dice «💾 Guardado en Neon» o «⚠️ Sin Neon». Sin Neon aparece además un aviso rojo en la página.
  En **Opciones y respaldo → Qué está guardado en la base** se ve cada dato guardado (plan, entidades, Diario, TC, padrones,
  sesiones de cada mes) y su fecha. El app acepta la cadena de Neon aunque se pegue con el `psql '…'` delante.

### Postgres gratis con Neon (recomendado)

1. Crear una cuenta en [neon.com](https://neon.com) y un proyecto (región en Estados Unidos, por ejemplo **AWS US East**).
2. En el proyecto: **Connect** → copiar la cadena de conexión (`postgresql://…neon.tech/neondb?sslmode=require…`).
3. Streamlit Cloud → el app → **Settings → Secrets** → agregar `DATABASE_URL = "…"` (entre comillas) y guardar.
4. El app se reinicia: al pie debe decir `Almacén: Postgres (….neon.tech)`. Restaurar el respaldo JSON y volver a subir
   Diario, tipo de cambio y archivos del mes (una sola vez: desde ahí quedan guardados).

La tabla `ralumin_kv` se crea sola. Neon apaga la base tras 5 minutos sin uso y la enciende sola al siguiente clic
(el primero tarda un segundo más); no pausa el proyecto ni borra datos por inactividad, a diferencia de Supabase.

## Secrets (Streamlit Cloud → Settings → Secrets)

```toml
APP_PASSWORD = "clave-para-entrar"
DATABASE_URL = "postgresql://usuario:clave@host/neondb?sslmode=require"   # necesario en Streamlit Cloud (Neon gratis)
GITHUB_TOKEN = "github_pat_..."     # opcional: para que "Actualizar maestros" guarde plan y entidades en datos/ del repositorio
ANTHROPIC_API_KEY = "sk-ant-..."    # opcional: IA solo en casos dudosos
```

`GITHUB_TOKEN`: token *fine-grained* con permiso **Contents: Read and write** solo sobre este repositorio.

## Instalación local

```bash
pip install -r requirements.txt
streamlit run app.py
python -m pytest -q          # 27 pruebas con datos ficticios
```

## Estructura

```
app.py                 ← interfaz Streamlit (solo dibuja)
ralumin/config.py      ← todo lo propio de Ralumin: grupos, cuentas, reglas, glosas, umbrales
motor/
  sesion.py            ← el mes: comprobantes, decisiones, bloques y estados
  grupos.py            ← grupo y cuenta de pago
  retenciones.py       ← reglas de retención, XML del comprobante de retención, padrones
  diario.py            ← lector del Diario de Contasis, memoria por proveedor, "ya contabilizado"
  exportar.py          ← Excel del bloque, Excel de revisión, resumen del mes
  glosas.py            ← glosa con el estilo de Ralumin
  maestros.py          ← plan, entidades, Diario: lectura y actualización (almacén / GitHub)
  almacen.py           ← Postgres o SQLite
  (copiados del app de compras v0.3.4) xml_parser, clasificador, pcge, reglas, plan_cuentas,
  tipo_cambio, detracciones, excel_newcontasis, texto, ia
tests/                 ← pruebas con XML y Diarios ficticios
```

## Pruebas pendientes en Contasis

| Prueba | Qué se importa | Qué decide |
|---|---|---|
| T1 | Factura con AK–AP de retención y AH = 104103 | Si la retención puede ir por plantilla |
| T3 | Un comprobante en dos filas (60 % / 40 %) | Si el reparto 60/40 puede ir por plantilla |
| T4 | Tres facturas en un orden conocido | Si Contasis numera los asientos en el orden de las filas |
| T5 | Factura en dólares | ✔ Hecha el 12/11/2026: J–S en soles, W = TC, AC = total en US$ (Contasis divide J–S entre W) |
