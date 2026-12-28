---
name: deals-zoho
description: Sincroniza el pipeline de Zoho CRM (Deals) con la pestaña Pipeline del Monitor de Cartera MX. Úsala cuando Fernanda diga "actualiza el pipeline", "sube los deals de Zoho", "sincroniza Zoho" o similar. También es el procedimiento que sigue la tarea programada deals-mx-diario.
---

# Sincronizar el pipeline de Zoho CRM

El repo es `~/Geo (Onedrive)/monitor-cartera-mx`, que es **público** (GitHub Pages sobre
`main`) — por eso este flujo nunca mete credenciales de Zoho en el repo. La
lectura de Zoho la hace quien corre esta skill (yo, con el conector MCP de
Zoho ya autorizado en la cuenta); `scripts/subir-deals-zoho.py` solo valida,
le da forma y publica lo que ya se leyó.

## Qué se trae

Módulo **Deals** de Zoho CRM, con `searchRecords` y este criterio exacto:

```
((Owner:equals:3525045000270215054)
 and((KAM:equals:Dafne de la Rosa)
  or(KAM:equals:Raúl Campos)
  or(KAM:equals:Karla Patiño)))
```

- `Owner:equals:3525045000270215054` — el usuario Zoho **KAM México**
  (`kammexico@geovictoria.pro`), dueño de todos los deals de México.
- El campo **KAM** (picklist propio de Deals, no el Owner) trae el nombre del
  KAM de cuenta — ahí es donde viven "Dafne de la Rosa", "Raúl Campos" y
  "Karla Patiño".
- No hace falta filtrar por `Territorio` aparte: con ese Owner y esos tres
  KAM ya da México (pero el script igual lo valida por si acaso).

Campos a pedir (`fields` de `searchRecords`):
`id,Deal_Name,Account_Name,KAM,Owner,Territorio,Stage,Producto_Soluci_n,Valor_del_trato_Global,Correo_KAM,Created_Time,Modified_Time,Mes_cierre_Cross_UP,Tipo_Trato,Monda_del_trato,N_Empleados_que_marcan,Valor_por_usuario_Global,Raz_n_de_P_rdida,Explicaci_n_Raz_n_P_rdida_Otro,Fecha_paso_a_Cierre_Perdido,Fecha_paso_a_Facturando`

(Mes de cierre, cross/up, moneda, usuarios y precio por usuario alimentan la pestaña KAMs; razón de pérdida, su explicación «Otro» y la fecha de paso a Cierre Perdido alimentan la sección «Deals perdidos» de la Matriz y de KAMs; la fecha de paso a Facturando alimenta «Métricas de cierre» de KAMs.)

`Amount` y `Closing_Date` (los campos estándar de Zoho) están vacíos en este
pipeline — el monto real vive en el campo custom **Valor_del_trato_Global**.

## Paginación

`searchRecords` devuelve como máximo 200 por página. Hoy son ~429 deals (3
páginas), y va a seguir creciendo — repetir con `page` incremental hasta que
`info.more_records` sea `false`, y juntar todas las páginas en **una sola
lista plana** antes de pasársela al script (no una por archivo).

## Deals con KAM pero creados por comercial (búsqueda extra)

A veces comercial crea a su nombre el deal de un cliente KAM y le pone el campo
KAM (p. ej. «Planificador Inteligente DOMUS», de Adriana Delgado con KAM Karla,
3-nov-2026). Con el criterio por Owner no aparecen, así que se suman a la lista
de deals con esta búsqueda (mismos `fields`; hoy es 1 deal, sale inline):

```
((Owner:not_equal:3525045000270215054)and(Stage:not_equal:Cierre Perdido)
 and((KAM:equals:Karla Patiño)or(KAM:equals:Raúl Campos)or(KAM:equals:Dafne de la Rosa)))
```

Lo que comercial perdió no se trae: no cuenta como pérdida del KAM. El script
los acepta y los informa con ⚠ «con KAM asignado pero otro Owner».

Ojo: a veces Zoho devuelve el KAM con caracteres rotos («Ra��l Campos»);
normalízalo a «Raúl Campos» antes de pasar el JSON al script.

## Módulos vendidos por comercial (segunda búsqueda)

La pestaña **Matriz módulos** también marca los módulos que vendió **comercial**
(dueño ≠ KAM México) a clientes de la cartera, p. ej. Ambiark compró
vacaciones con Alfredo Fuentes. Se trae con una segunda `searchRecords` sobre
Deals, usando el criterio `CRITERIO_COMERCIAL` de `scripts/subir-deals-zoho.py`
(cópialo de ahí; ya está armado con las 15 condiciones que admite Zoho):
Territorio México, Owner ≠ KAM México, cualquier etapa salvo Cierre Perdido y Facturación congelada,
y producto de módulo. Son ~170 deals, una sola página. El script publica todos los vendidos (7 / 8) y,
de los abiertos (1 a 6), solo los de cuentas que están en `cartera.xlsx` (por id de Zoho o por nombre),
para que la Matriz muestre como «C» lo que comercial está trabajando en clientes de la cartera
(p. ej. Boburham/SEICSA, Alertas en etapa 6 con Alejandra Anzaldo y sin KAM).

Si la respuesta es chica, el conector la devuelve inline y no queda en un
archivo. Para que se guarde, pide la búsqueda **sin `fields`** (todos los
campos); así el resultado pesa lo suficiente para que el conector lo guarde en
disco. Vuelca la lista `data` a `/tmp/deals-comercial-raw.json`.

Además, la búsqueda con OR de los tres KAM pagina de forma inestable (una página
repite deals de otra). Es más seguro hacer **una búsqueda por KAM**
(`(Owner:equals:…)and(KAM:equals:<nombre>)`) y juntar.

## Eventos asociados a los deals (cuarta búsqueda)
El campo **Eventos asociados** (`Eventos_asociados`) de Deals NO viene en `searchRecords` (ni con ni sin `fields`); solo `getRecord`. Por eso se arma por el lado del evento:
1. `searchRecords` en el módulo **Eventos** con `word: "MX"`, `per_page: 200` (hoy 33 eventos de México; cada uno con `id` y `Name`).
2. Por cada evento, `getRelatedRecords` con `parentRecordModule: "Eventos"`, `parentRecord: <id>`, `relatedList: "Deals45"`, `fields: "Deals_asociados"`, `perPage: 200`. Cada elemento trae `Deals_asociados: {name, id}` (el `id` de nivel superior es el del registro de enlace: se ignora). Una respuesta vacía (204) = evento sin deals.
3. Junta todo en una lista plana `{evento_id, evento, deal_id, deal_name}` → `/tmp/deals-sync/eventos-deals.json`. Escribe los ids por código, no a mano; compara el conteo de cada evento con `info.count`.
Si falla, omite `--eventos` en el Paso 4: el script conserva los eventos que cada deal ya tenía (los deals nuevos quedan sin evento hasta la próxima corrida buena).

## Implementaciones abiertas (tercera búsqueda)

La Matriz módulos marca con 🔧 las cuentas con una implementación abierta. Se traen con `searchRecords`
sobre el módulo **Implementaciones** con `CRITERIO_IMPLEMENTACIONES` del script. Pídelas **sin `fields`**
para que la respuesta se guarde en archivo, y vuelca la lista `data` a `/tmp/implementaciones-raw.json`.
Ojo: los paréntesis dentro de un valor rompen el criterio; por eso la etapa 4 se pide con `starts_with:4.`.

Para marcar **cliente nuevo** (fila morada) se cuentan además TODAS las implementaciones de México por
cuenta: `searchRecords` con `(Pa_s:equals:México)`, sin `fields`, recorriendo páginas y deduplicando por
`id`; vuelca la lista a `/tmp/implementaciones-todas.json` y pásala con `--implementaciones-todas`.
Con esa misma lista el script arma `implementaciones_resumen` ({id de cuenta: [total, abiertas, finalizadas con éxito]}),
que es de donde sale «Implementando» en Salud: implementación abierta (0 a 4 o Detenida) y ninguna finalizada con
éxito (5. Finalizada Conforme / 6. Finalizada sin capacitación). Abandono, Solicitud Rechazada y «Finalizado por no
show / sin uso» no cuentan como éxito. Ya no se usa la columna «Implementando?» del Excel (solo de respaldo).

## Antes de publicar: traer la cartera (Cuentas Postventa → cartera.xlsx)

Cada vez que se actualizan los deals, primero se copia el Excel **«Cuentas Postventa»** de OneDrive
(`~/Library/CloudStorage/OneDrive-VictoriaS.A/PostVenta/Cuentas Postventa.xlsx`) al repo como `cartera.xlsx`:

```bash
cd "~/Geo (Onedrive)/monitor-cartera-mx" && scripts/copiar-cartera.sh
```

El script solo **lee** el Excel original (nunca lo modifica), valida que la primera hoja sea «MARE MX», y si
cambió hace commit + push **solo de `cartera.xlsx`**. Va antes de `subir-deals-zoho.py` porque ese script usa
`cartera.xlsx` para decidir qué deals abiertos de comercial son de cuentas de la cartera. En el reporte, di si
la cartera se actualizó (y la hora en que se guardó el Excel) o si ya estaba al día.

## Publicar

1. Volcar la lista combinada a un JSON temporal, por ejemplo
   `/tmp/deals-zoho-raw.json` (fuera del repo — nunca dentro de
   `~/Geo (Onedrive)/monitor-cartera-mx`, para no arriesgarse a commitear un archivo de
   trabajo a medio hacer).
2. Correr:
   ```bash
   cd ~/Geo/monitor-cartera-mx && python3 scripts/subir-deals-zoho.py /tmp/deals-zoho-raw.json --comercial /tmp/deals-comercial-raw.json --implementaciones /tmp/implementaciones-raw.json --implementaciones-todas /tmp/implementaciones-todas.json
   ```
   Sin `--comercial` se conservan los deals de comercial que ya estaban publicados.
   El script valida (Owner, Territorio, KAM, rango de totales, solape contra
   lo publicado), arma `deals-mx.json`, y si hay cambios hace commit + push a
   `main` solo. `--dry-run` para revisar sin escribir nada.
3. Reportar el diff que imprime el script (deals nuevos, los que salieron del
   pipeline, y los que cambiaron de etapa) — eso es lo que le interesa a
   Fernanda de la corrida, no el detalle mecánico.

Si el script se detiene por solape/rango sospechoso y el cambio es real
(pipeline reorganizado, cuenta reasignada de KAM, etc.), correr de nuevo con
`--forzar`.

## Dónde se ve

Pestaña **Pipeline** del dashboard: tablero en columnas por etapa (estilo
kanban), con filtro de KAM y buscador, más un resumen "Pipeline y Forecast
por mes" (Pipeline = etapa 4-5, Forecast = etapa 6-7, agrupado por mes de
última actualización — no hay fecha de cierre estimada cargada en Zoho). El
botón "↻ Recargar datos" también refresca `deals-mx.json` sin recargar la
página.
