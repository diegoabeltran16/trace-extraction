# trace-meeting

**Tipo:** especificación algorítmica en pseudocódigo  
**Versión documental:** 0.1  

## 1. Propósito

Registrar eventos de calendario y comunicaciones de reuniones de Microsoft Teams de una cuenta autorizada; conservar evidencia JSON de los objetos recuperados de Graph; vincular reuniones con hilos por evidencia explícita de identidad; y verificar la integridad lógica del conjunto de registros.

## 2. Configuración y modelo de datos

| Parámetro | Valor de referencia |
|---|---|
| Fuente | Microsoft Graph / Outlook Calendar y Microsoft Teams |
| Persistencia | SharePoint: cuatro listas y una biblioteca de evidencias |
| Programación | 00:30, 06:30, 12:30, 18:30, hora de Bogotá |
| Piso temporal | 2026-09-01T05:00:00Z (1 de septiembre de 2026, 00:00 en Bogotá) |
| Horizonte del calendario | Fecha UTC de ejecución + 365 días |
| Paginación Graph | Eventos: 100 solicitados por página; hilos y mensajes: 50 |
| Límites de bucles Graph | 60 iteraciones y una hora por cada bucle Until |
| Cuenta | `CUENTA_FUENTE` (parámetro de despliegue; dirección omitida) |

| Entidad | Almacenamiento de referencia | Identidad de origen | Clave interna |
|---|---|---|---|
| Reunión | `trace-reuniones` | `EventId` | `ReunionKey = R-######` |
| Hilo Teams | `trace-teams-hilo` | `ChatId` | `TeamsKey = T-######` |
| Mensaje Teams | `trace-teams` | `ChatId + "\|" + TeamsMessageId` (`MessageNaturalKey`) | `TeamsMessageKey = TM-######` |
| Relación | `trace-reuniones-relaciones` | `ReunionKey + "\|" + TeamsKey` (`RelacionNaturalKey`) | `RelacionKey = REL-######` |

Las claves internas se forman con el ID del registro de persistencia en seis dígitos. La relación mensaje → reunión es indirecta, mediante `TeamsKey` y `ReunionKey` del hilo; no se replica `ReunionKey` en cada mensaje.

```text
REUNION (ReunionKey) ← RELACION → HILO (TeamsKey) ← MENSAJE (TeamsMessageKey)
```

Evidencias en la biblioteca `Evidencia de reuniones`:

```text
Evidencia de reuniones/
    R-######/R-######.json
    T-######/TM-######.json
```

## 3. Pseudocódigo maestro

```text
ALGORITMO trace-meeting
    AL activarse la programación:
        00_CONTROL()
        10_REUNIONES_INGESTA()
        12_REUNIONES_EVIDENCIA()
        20_TEAMS_HILOS()
        varMensajesGraphActuales ← []
        30_TEAMS_MENSAJES(varMensajesGraphActuales)
        32_TEAMS_EVIDENCIA(varMensajesGraphActuales)
        50_RELACIONES()
        80_RECONCILIACION()
    FIN
FIN ALGORITMO
```

Las etapas se encadenan por ejecución satisfactoria. No se incluye un módulo `90_CHECKPOINT` en la secuencia ejecutable.

### 00_CONTROL

```text
FechaEjecucionUtc ← AHORA_UTC()
FuenteCuenta ← CUENTA_FUENTE
PISO ← 2026-09-01T05:00:00Z
HORIZONTE ← AHORA_UTC() + 365 días
```

El instante de ejecución se reutiliza en las operaciones de procesamiento, importación y construcción de evidencia según corresponda.

### 10_REUNIONES_INGESTA

```text
url ← /me/calendar/calendarView?startDateTime=PISO&endDateTime=HORIZONTE&$top=100

MIENTRAS url no esté vacía (dentro del límite del bucle):
    pagina ← GET url

    PARA CADA evento EN pagina.value:
        datos ← normalizar_evento(evento, FuenteCuenta, FechaEjecucionUtc)
        existente ← buscar primer registro por EventId = evento.id

        SI existente no existe:
            nuevo ← crear reunión con datos,
                     FechaImportacion = FechaEjecucionUtc,
                     EstadoProcesamiento = "Importado",
                     EstadoJSON = "Pendiente"
            asignar ReunionKey = "R-" + FORMATEAR(nuevo.ID, 6 dígitos)
        SINO SI evento.changeKey = existente.ChangeKey:
            SI existente.ReunionKey está vacía:
                asignar ReunionKey derivada de existente.ID
                EstadoProcesamiento ← "Reparado"
                EstadoJSON ← "Pendiente"
                FechaProcesamiento ← FechaEjecucionUtc
            FIN SI
        SINO:
            actualizar existente con datos normalizados
            EstadoProcesamiento ← "Actualizado"
            EstadoJSON ← "Pendiente"
        FIN SI
    FIN PARA

    url ← pagina.@odata.nextLink o ""
FIN MIENTRAS
```

Normalización: identificadores (`EventId`, `ICalUId`, `UID`, `ChangeKey`), fechas de inicio, fin, creación y modificación; duración en minutos; zonas horarias; asunto, tipo, estado de cancelación, todo el día, recurrencia y series; organizador y asistentes (colección serializada y cantidad), respuesta, ubicación, importancia, sensibilidad, disponibilidad, proveedor de reunión en línea, `JoinUrl` (con alternativa `onlineMeetingUrl`), `WebLink`, adjuntos y vista previa del cuerpo. Se registra la cuenta fuente y fecha de procesamiento. Los valores ausentes se tratan mediante los valores predeterminados de la implementación.

### 12_REUNIONES_EVIDENCIA

```text
pendientes ← listar reuniones con EstadoJSON = "Pendiente" o NULO

PARA CADA reunion EN pendientes:
    buscar carpeta reunion.ReunionKey
    SI no existe:
        crear carpeta reunion.ReunionKey
    FIN SI

    SI reunion.EstadoJSON != "Completo":
        eventoGraph ← GET /me/events/{EventId}
        evidencia ← {
            schemaVersion: "1.0",
            ReunionKey: reunion.ReunionKey,
            SharePointItemId: reunion.ID,
            FechaExportacion: FechaEjecucionUtc,
            Fuente: "Microsoft Graph / Outlook Calendar",
            EventoGraph: eventoGraph
        }
        nombre ← reunion.ReunionKey + ".json"
        buscar archivo por nombre exacto y tipo archivo
        SI existe:
            actualizar contenido JSON del archivo encontrado
        SINO:
            crear nombre en carpeta reunion.ReunionKey
        FIN SI
        metadata ← obtener metadatos por ruta esperada
        actualizar reunion con JsonUrl, EstadoJSON = "Completo",
                  FechaExportacionEvidencia = metadata.LastModified
    FIN SI
FIN PARA
```

### 20_TEAMS_HILOS

```text
url ← /me/chats filtrado por chatType = "meeting" y createdDateTime >= PISO,
       $top=50

MIENTRAS url no esté vacía (dentro del límite del bucle):
    pagina ← GET url
    PARA CADA chat EN pagina.value:
        SI chat.chatType = "meeting" Y chat.createdDateTime >= PISO:
            datos ← normalizar_hilo(chat, FuenteCuenta, FechaEjecucionUtc)
            existente ← buscar primer registro por ChatId = chat.id

            SI existente no existe:
                nuevo ← crear hilo con datos, EstadoProcesamiento = "Importado"
                asignar TeamsKey = "T-" + FORMATEAR(nuevo.ID, 6 dígitos)
            SINO SI fecha_ultima_actualizacion coincide a precisión de segundo:
                SI existente.TeamsKey está vacía:
                    asignar TeamsKey derivada de existente.ID
                    EstadoProcesamiento ← "Reparado"
                    FechaProcesamiento ← FechaEjecucionUtc
                FIN SI
            SINO:
                actualizar hilo con datos y EstadoProcesamiento = "Actualizado"
                conservar TeamsKey o reconstruirla si está vacía
            FIN SI
        FIN SI
    FIN PARA
    url ← pagina.@odata.nextLink o ""
FIN MIENTRAS
```

Normalización: `ChatId`, `TipoChat`, tema, fechas de creación y última actualización, `WebUrl`, `CalendarEventId`, `JoinWebUrl`, identidad y nombre del organizador, cuenta fuente y fecha de procesamiento. Se conserva el vínculo a reunión por la lógica de relaciones posterior.

### 30_TEAMS_MENSAJES

La matriz temporal `varMensajesGraphActuales` se inicializa con `json('[]')` en Power Automate. No es almacenamiento permanente.

```text
hilos ← listar hilos con TipoChat = "meeting" y FechaCreacion >= PISO

PARA CADA hilo EN hilos:
    url ← /me/chats/{ChatId}/messages?$top=50&$orderby=createdDateTime desc

    MIENTRAS url no esté vacía (dentro del límite del bucle):
        pagina ← GET url
        PARA CADA mensaje EN pagina.value:
            SI mensaje.createdDateTime >= PISO:
                datos ← normalizar_y_enriquecer(mensaje, hilo)

                agregar a varMensajesGraphActuales:
                    { ChatId: hilo.ChatId,
                      TeamsMessageId: mensaje.id,
                      MensajeGraph: mensaje original }

                clave ← hilo.ChatId + "|" + mensaje.id
                existente ← buscar primer registro por MessageNaturalKey = clave

                SI existente no existe:
                    nuevo ← crear mensaje con datos,
                             FechaImportacion = FechaEjecucionUtc,
                             EstadoProcesamiento = "Importado",
                             EstadoJSON = "Pendiente"
                    asignar TeamsMessageKey = "TM-" + FORMATEAR(nuevo.ID, 6 dígitos)
                SINO SI ETag normalizado != ETag existente:
                    actualizar existente con datos
                    conservar o reparar TeamsMessageKey
                    EstadoProcesamiento ← "Actualizado"
                    EstadoJSON ← "Pendiente"
                SINO SI requiere_mantenimiento(existente):
                    actualizar datos normalizados
                    conservar o reparar TeamsMessageKey
                    no modificar explícitamente EstadoJSON ni EstadoProcesamiento
                FIN SI
            FIN SI
        FIN PARA

        SI pagina.value está vacía O fecha del último mensaje < PISO:
            url ← ""
        SINO:
            url ← pagina.@odata.nextLink o ""
        FIN SI
    FIN MIENTRAS
FIN PARA
```

`requiere_mantenimiento`: clave interna vacía o cantidades de adjuntos, menciones o reacciones nulas o iguales a -1.

`normalizar_y_enriquecer`: identidad natural del mensaje, clave del hilo, `ChatId`, `ReplyToId`, ETag, tipo y fechas; remitente y tipo de identidad, indicador de mensaje de usuario o evento del sistema y tipo de evento; contenido original y texto convertido desde HTML; cantidades e indicadores de adjuntos, menciones y reacciones; indicadores de presencia de URL e imagen a partir del contenido original; asunto, resumen, importancia, locale, URL, fechas de edición y eliminación; cuenta fuente y fecha de procesamiento. Las colecciones ausentes se consideran vacías.

### 32_TEAMS_EVIDENCIA

Esta etapa incorpora la corrección validada en ejecución: no utiliza el GET individual de mensajes que devolvía `403 InsufficientPrivileges`. Reutiliza el objeto obtenido en `30_TEAMS_MENSAJES` durante la misma ejecución.

```text
pendientes ← listar mensajes con EstadoJSON = "Pendiente" o NULO

PARA CADA registro EN pendientes:
    SI no existe carpeta registro.TeamsKey:
        crear carpeta registro.TeamsKey
    FIN SI

    coincidencias ← filtrar varMensajesGraphActuales donde:
        ChatId = registro.ChatId Y TeamsMessageId = registro.TeamsMessageId

    mensajeGraph ← PRIMERO(coincidencias).MensajeGraph

    evidencia ← {
        schemaVersion: "1.0",
        TeamsMessageKey: registro.TeamsMessageKey,
        TeamsKey: registro.TeamsKey,
        MessageNaturalKey: registro.MessageNaturalKey,
        SharePointItemId: registro.ID,
        FechaExportacion: FechaEjecucionUtc,
        Fuente: "Microsoft Graph / Microsoft Teams",
        MensajeGraph: mensajeGraph
    }

    nombre ← registro.TeamsMessageKey + ".json"
    buscar archivo por nombre exacto y tipo archivo
    SI existe:
        actualizar contenido JSON del archivo encontrado
    SINO:
        crear nombre en carpeta registro.TeamsKey
    FIN SI
    metadata ← obtener metadatos por ruta esperada
    actualizar registro con JsonUrl, EstadoJSON = "Completo",
              FechaExportacionEvidencia = metadata.LastModified
FIN PARA
```

**Límite relevante:** la versión probada utiliza `first()` sin validar explícitamente que exista exactamente una coincidencia ni que el objeto sea no nulo. El éxito de la prueba no demuestra el comportamiento para cero o múltiples coincidencias. La guardia de cardinalidad se discutió, pero se retiró; no se incorpora aquí como si estuviera implementada. Una mejora futura debería impedir toda escritura de evidencia o marcado como completo si la coincidencia no es inequívoca.

### 50_RELACIONES

```text
reuniones ← listar reuniones con FechaInicio >= PISO
hilos ← listar hilos tipo "meeting" con FechaCreacion >= PISO

PARA CADA hilo EN hilos:
    coincidencias ← filtrar reuniones donde:
        hilo.JoinWebUrl no esté vacía Y reunion.JoinUrl no esté vacía
        Y reunion.JoinUrl = hilo.JoinWebUrl (igualdad exacta)

    SI CANTIDAD(coincidencias) = 1:
        reunion ← PRIMERO(coincidencias)
        clave ← reunion.ReunionKey + "|" + hilo.TeamsKey
        existente ← buscar primer registro por RelacionNaturalKey = clave

        valores ← {
            Title y RelacionNaturalKey: clave,
            ReunionKey: reunion.ReunionKey,
            TeamsKey: hilo.TeamsKey,
            EstadoRelacion: "Confirmada",
            MetodoRelacion: "URL_EXACTA",
            NivelConfianza: "MuyAlta",
            RelacionActiva: VERDADERO,
            RequiereRevisionHumana: FALSO,
            CoincideJoinUrl: VERDADERO,
            ReglaVersion: "R01-v1.0"
        }

        SI existente no existe:
            nuevo ← crear relación con valores y FechaEvaluacion = FechaEjecucionUtc
            asignar RelacionKey = "REL-" + FORMATEAR(nuevo.ID, 6 dígitos)
        SINO SI clave interna, título, extremos o indicadores de regla no coinciden:
            actualizar relación con valores, clave interna esperada y FechaEvaluacion
        FIN SI

        SI hilo.ReunionKey != reunion.ReunionKey:
            actualizar hilo.ReunionKey
        FIN SI
    SINO:
        no crear ni modificar relación por esta regla
        // La implementación distingue 0 coincidencias de múltiples,
        // pero no ejecuta acciones de persistencia en esas ramas.
    FIN SI
FIN PARA
```

La regla no realiza comparación aproximada de asunto, horario u organizador; tampoco desactiva automáticamente relaciones anteriores cuando desaparece una coincidencia.

### 80_RECONCILIACION

Módulo de solo lectura. Consulta las cuatro listas y calcula anomalías en memoria. No crea ni modifica registros.

```text
R ← reuniones con FechaInicio >= PISO
T ← hilos tipo "meeting" con FechaCreacion >= PISO
M ← mensajes con FechaCreacion >= PISO
L ← relaciones con FechaEvaluacion >= PISO

A ← relaciones de L donde:
    EstadoRelacion = "Confirmada" Y RelacionActiva = VERDADERO
    Y RequiereRevisionHumana = FALSO
    Y ReunionKey y TeamsKey no estén vacías

RC01 ← CANTIDAD(R.ReunionKey) - CANTIDAD(UNICOS(R.ReunionKey))
RC02 ← CANTIDAD(T.TeamsKey) - CANTIDAD(UNICOS(T.TeamsKey))
RC03 ← CANTIDAD(M.TeamsMessageKey) - CANTIDAD(UNICOS(M.TeamsMessageKey))
RC04 ← CANTIDAD(M.MessageNaturalKey) - CANTIDAD(UNICOS(M.MessageNaturalKey))

RC05 ← contar mensajes cuyo TeamsKey no existe en T
RC06 ← contar mensajes cuyo TeamsKey existe en T,
       pero la pareja (TeamsKey, ChatId) no existe en T
RC07 ← contar hilos con ReunionKey no vacía que no existe en R
RC08 ← contar relaciones de A cuyo TeamsKey existe en T,
       pero la pareja (TeamsKey, ReunionKey) no existe en T
RC09 ← contar hilos cuya pareja (TeamsKey, ReunionKey) existe en A,
       y cuyo JoinWebUrl está vacío o cuya pareja (ReunionKey, JoinWebUrl)
       no coincide con una pareja (ReunionKey, JoinUrl) de R
RC10 ← CANTIDAD(A.TeamsKey) - CANTIDAD(UNICOS(A.TeamsKey))

ResumenReconciliacion ← objeto con los diez contadores RC01..RC10

SI algún contador > 0:
    EstadoReconciliacion ← "ConAnomalias"
SINO:
    EstadoReconciliacion ← "Consistente"
FIN SI

emitir ResumenReconciliacion y EstadoReconciliacion
```

En los controles RC01–RC04 y RC10 se cuenta el exceso de ocurrencias, no el número de claves distintas repetidas. Los controles RC05–RC09 tienen el alcance específico de los filtros anteriores; no acreditan exhaustividad de la fuente ni validez de todos los archivos. `Consistente` significa que esos diez controles dieron cero en los datos consultados. El estado técnico verde del flujo no equivale necesariamente a `Consistente`.

## 4. Garantías y límites observables

- Las búsquedas previas y comparaciones de `ChangeKey`, fecha de actualización y ETag reducen duplicados y escrituras; no constituyen por sí mismas restricciones de unicidad transaccional ni garantía de captura exhaustiva.
- La evidencia JSON conserva la representación de Graph obtenida por la operación correspondiente, no el contenido binario de todos los adjuntos o una captura independiente de cada recurso relacionado.
- Las evidencias pendientes se crean o actualizan con un nombre determinista. Las marcas de completitud dependen del éxito de obtención de metadatos, no de una verificación criptográfica del contenido.
- La matriz de mensajes es temporal y depende de que la fuente devuelva los mensajes pendientes durante la ejecución actual. No se ha acreditado comportamiento seguro para todas las ausencias, duplicados, límites de paginación o concurrencia.
- El horizonte, filtros y límites de paginación delimitan el universo de datos consultado. Las lecturas de listas de reconciliación tienen paginación configurada en 5000 registros; el control no prueba integridad de registros no recuperados.
- Los registros de relaciones se mantienen por la regla de coincidencia única. No hay una estrategia de desactivación automática de relaciones obsoletas ni una cola persistente de casos ambiguos en esta definición.
- Los errores de acciones bloquean las acciones dependientes configuradas para ejecutarse tras éxito. No se afirma que haya recuperación transaccional global.

## 5. Extensión evaluable: 90_CHECKPOINT (no implementado)

Se diseñó conceptualmente un archivo de estado persistente con fecha de ejecución, resumen de reconciliación, estado y versión de regla. No se implementó por disponibilidad de tiempo; por tanto no forma parte del pseudocódigo ejecutado. El resultado de `80_RECONCILIACION` permanece disponible como salida de acciones en el historial de ejecución, sujeto a su retención.

Solo se justificará implementar el checkpoint si surge una necesidad de consulta externa, monitorización o auditoría persistente que el historial actual no cubra.

## 6. Referencias y alcance documental

- `trace-reuniones.md`: definición base de la programación y módulos 00–80, disponible desde el 30 de octubre de 2026.
- `Pasted text(20261117-003331).txt`: definición del bucle de mensajes anterior a la corrección.
- `Pasted text(20261117-005759).txt`: estado intermedio del módulo 32; completado documentalmente con los cambios finales confirmados en la conversación (eliminación del GET individual, encadenamiento del Compose al filtro, matriz inicializada con `json('[]')`, captura de mensajes originales y prueba exitosa reportada por el usuario).

No se dispone de una nueva exportación integral posterior a esa corrección. Los identificadores de etapa preservan los nombres de los módulos originales; el nombre `trace-meeting` es documental. Se omiten direcciones de cuenta, URL institucional, GUID y referencias de conexión.
