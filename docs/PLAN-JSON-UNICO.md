# Plan: un solo JSON por job

Estado: diseño aprobado el 30/12/2026. La parte de la página (etapas 1, 2 y 5) está programada en la versión 1.8.337; los plugins y AutoMR siguen su propio repositorio.

## Objetivo

Cada job usa un solo archivo, `<job>_Pole_Calculator.json`. De ahí leen AutoExisting, AutoProposed y AutoMR, y ahí mismo AutoProposed guarda los MS de O-Calc. El Fiber Plan queda fuera: se sigue importando igual.

| Hoy | Después |
|---|---|
| `_AutoExisting.json` | Desaparece. AutoExisting lee el archivo del job |
| `_AutoProposed.json` | Desaparece. AutoProposed lee el archivo del job |
| `_AutoMR.json` | Desaparece. AutoMR lee el archivo del job |
| ` Midspans.json` | Desaparece. AutoProposed lo guarda en el archivo del job |
| `_Pole_Calculator.json` | Es el único que queda |

## Decisiones

1. La página calcula y los plugins solo leen. Las reglas viven en un solo lugar.
2. Desaparecen los botones Export PLA Proposed, Export MR, Export AutoExisting y Update O-CALC.
3. La página guarda sola. El botón Save se queda, para elegir el archivo la primera vez y para forzar un guardado.
4. Los MS de O-Calc aparecen solos en la página. Se pueden cambiar a mano, y el cambio dura hasta que AutoProposed vuelva a correr en ese poste.
5. Los plugins y AutoMR ya no aceptan los archivos viejos. Un job viejo se abre en la página y se guarda con el formato nuevo.

## Formato del archivo

```json
{
  "app": "pole-calculator",
  "fileVersion": 2,
  "appVersion": "1.8.x",
  "saveId": "identificador nuevo en cada guardado",
  "exportedAt": "...",
  "state": { },
  "exports": {
    "autoExisting": { "ready": true, "reason": "", "data": { } },
    "autoProposed": { "ready": true, "reason": "", "data": { } },
    "autoMR": { "ready": false, "reason": "qué falta y en qué poste", "data": null }
  },
  "ocalc": {
    "poles": { "<id>": { "runId": "...", "writtenAt": "...", "spans": [ ] } }
  }
}
```

- `state` y `exports` los escribe solo la página. `ocalc` lo escribe solo AutoProposed.
- El contenido de cada `data` es el mismo que hoy llevan los archivos separados.
- `ready: false` hace que el plugin se detenga y muestre `reason`.

## Bugs posibles y cómo se evitan

### Pueden perder datos

| # | Qué puede pasar | Solución |
|---|---|---|
| 1 | O-Calc escribe los MS con la página abierta, y el autoguardado los borra | Antes de guardar, la página relee el archivo y conserva `ocalc` |
| 2 | AutoProposed escribe mientras la página guarda, y se pierde lo último editado | El plugin relee justo antes de escribir, cambia solo `ocalc`, y repite si `saveId` cambió. La página vuelve a revisar después de guardar |
| 3 | Hay dos pestañas, o dos computadoras por Google Drive, con el mismo job, y una pisa a la otra | Si el `saveId` del archivo no es el último que esta pestaña leyó o guardó, se pausa el autoguardado y se pregunta |
| 4 | La página recuerda un solo archivo para todas las pestañas. Con dos jobs abiertos, al recargar se abriría o guardaría el equivocado | Recordar el archivo por pestaña y comprobar el nombre del job antes de escribir |
| 5 | Se importa un Excel nuevo y el autoguardado cae sobre el job anterior | Un Excel nuevo suelta el archivo. No hay autoguardado hasta elegir otro |
| 6 | Un error se guarda solo, y ya no sirve cerrar sin guardar | Conservar en el navegador las últimas 10 versiones de cada job, con opción de regresar a una |
| 7 | Hoy AutoProposed vacía todo el archivo de Midspans al empezar, aunque corra en un solo poste (`PoleMidspanService.ResetJob`) | Reemplazar solo los postes que se corrieron |
| 8 | Se corta la escritura a la mitad y el JSON queda dañado | El plugin escribe un temporal, lo valida y luego reemplaza. Chrome ya reemplaza al cerrar |

### Pueden dar un resultado equivocado

| # | Qué puede pasar | Solución |
|---|---|---|
| 9 | El plugin lee algo que aún no se guardaba | Autoguardado corto, indicador "Guardado / Guardando", y el plugin muestra la hora del archivo antes de correr |
| 10 | Al recargar, los MS del archivo pisan un cambio hecho a mano | Cada poste guarda el último `runId` aplicado. La misma corrida no se aplica dos veces |
| 11 | Undo quita los MS y la página los vuelve a poner enseguida | El `runId` aplicado queda fuera del historial de Undo |
| 12 | Se cambia una altura después de correr O-Calc y el MS queda viejo | Marcar ese MS como desactualizado, sin borrarlo |
| 13 | C# cambia el formato de las fechas y decimales de `state` al reescribir el archivo | Leer las fechas como texto (`DateParseHandling.None`) y los números como `decimal`, y comprobar que `state` queda igual |
| 14 | Falta un dato en un poste y se usa un resultado anterior | `exports` se calcula completo en cada guardado. Si falta algo, `ready: false` y sin datos |
| 15 | El archivo guardado siempre dice versión `1.8.223` (`store.js:6`), así que no se sabe quién lo generó | Guardar la versión real en `appVersion`, y rechazar un `fileVersion` desconocido |
| 16 | Se renombra un poste después de correr O-Calc | Buscarlo con los alias que ya guarda la página, y avisar si no aparece |

### Pueden estorbar

| # | Qué puede pasar | Solución |
|---|---|---|
| 17 | El Save de hoy descarga una copia cuando falla. En automático llenaría Descargas | El autoguardado nunca descarga ni abre ventanas. Si falla, avisa y reintenta |
| 18 | Al recargar, Chrome pide permiso otra vez | Un botón "Continuar con `<job>`" que pide el permiso con un clic |
| 19 | Firefox no permite guardar en el mismo archivo | Avisar que ahí no hay autoguardado. Se recomienda Chrome o Edge |
| 20 | Guardar en cada tecla vuelve lenta la página | Esperar 2 segundos sin cambios, y nunca dos guardados a la vez |
| 21 | AutoMR guarda en la extensión el archivo completo | Guardar solo la parte `autoMR` y borrar el plan viejo |
| 22 | Hay varios `*_Pole_Calculator.json` junto al ZIP | AutoExisting usa el único que haya. Si hay varios, pregunta |

### Orden de publicación

23. Si la página sale en `main` sin los botones antes de instalar los plugins nuevos, nadie puede correr AutoExisting, AutoProposed ni AutoMR. Por eso la página nueva se queda en `development` hasta que los plugins y la extensión estén instalados y probados en todas las computadoras que los usan.

## Etapas

### 1. Página: formato nuevo
- `js/core/persistence.js` (`savePayload`): agregar `fileVersion`, `appVersion`, `saveId`, `exports` y conservar `ocalc`.
- Módulo nuevo `js/export/job-exports.js`: reúne los resultados de `autoexisting-export.js`, `compact-autoproposed.js` y `auto-mr-export.js`, con su motivo cuando falte algo.
- Esquema nuevo en `schemas/` para el archivo completo.
- **Listo cuando:** los tres bloques son iguales a los archivos que se exportan hoy.

### 2. Página: autoguardado y MS
- Módulo nuevo `js/core/autosave.js`: espera, cola, relectura, conflictos y versiones anteriores.
- `js/import/midspan-json-import.js`: leer `ocalc` y aplicar solo corridas nuevas.
- Revisar el archivo al recargar, al volver a la ventana y antes de guardar.
- **Listo cuando:** pasan las pruebas de los bugs 1 a 6 y 9 a 12.

### 3. Plugins
- Partir del código que ya está instalado, que incluye Xarm Steel y el midspan leído de la gráfica.
- Lector compartido en `Shared/` que valida `app`, `fileVersion` y `ready`.
- `AutoExistingRunner.cs` e `ImportExistingJob.cs`: leer `exports.autoExisting` y buscar `*_Pole_Calculator.json`.
- `AutoProposedRunner.cs`: leer `exports.autoProposed`.
- `PoleMidspanService.cs`: escribir `ocalc` por poste.
- **Listo cuando:** pasan las pruebas de contrato y una corrida en una copia del job.

### 4. AutoMR
- `plan.js` y `popup.js`: leer `exports.autoMR` y rechazar los archivos viejos con un mensaje claro.

### 5. Quitar botones
- Quitar los cuatro botones y su código. En su lugar, mostrar por cada uno "Listo" o lo que falta.

### 6. Prueba completa y publicación
1. Abrir un job, editar y esperar el autoguardado.
2. Correr AutoExisting y AutoProposed en una copia.
3. Volver a la página y comprobar los MS.
4. Cambiar un MS a mano y recargar.
5. Correr AutoProposed otra vez en un solo poste.
6. Cargar el job en AutoMR.
7. Instalar los plugins y la extensión en todas las computadoras.
8. Pasar la página a `main`.

## Cómo regresar

Los plugins actuales se respaldan antes de instalar. El `state` no cambia de forma, así que la versión anterior de la página puede abrir un archivo nuevo.
