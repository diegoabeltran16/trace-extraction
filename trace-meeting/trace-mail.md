# trace-mail

**Tipo:** especificación algorítmica en pseudocódigo  
**Versión documental:** 0.1  

## 1. Propósito

Registrar la correspondencia entrante y saliente de una cuenta autorizada, agruparla por conversación y asociar a cada mensaje una evidencia EML recuperable. Separar la identificación y almacenamiento de los registros de la conservación de su evidencia.

## 2. Configuración y modelo de datos

| Parámetro | Valor en la implementación de referencia |
|---|---|
| Fuente | Microsoft Graph / Outlook |
| Persistencia | SharePoint: registro de hilos, registro de correos y biblioteca de evidencia |
| Frecuencia | Diaria, a las 00:00, 06:00, 12:00 y 18:00, hora de Bogotá |
| Ventana | Últimos 7 días según `receivedDateTime` |
| Consulta | `/me/messages`, orden descendente por recepción, `$top=500` |
| Cuenta | `CUENTA_FUENTE` (parámetro de despliegue; dirección omitida) |

| Entidad | Identidad de origen | Identidad interna |
|---|---|---|
| Hilo | `ConversationId` | `HiloKey = H-` + ID de persistencia de seis dígitos |
| Correo | `MessageId` | ID del registro de correo; se utiliza en el nombre EML |
| Evidencia | Nombre EML determinista | Ruta dentro de la carpeta `HiloKey` |

`InternetMessageId` se conserva como metadato, pero no es la clave de búsqueda utilizada en esta versión.

## 3. Pseudocódigo maestro

Los identificadores de etapa siguientes son exclusivamente documentales; no representan nuevos módulos desplegados en Power Automate.

```text
ALGORITMO trace-mail
    AL activarse la programación:
        mensajes ← consultar_correspondencia(CUENTA_FUENTE,
                     desde = AHORA_UTC() - 7 días,
                     ordenar_por = receivedDateTime DESC,
                     limite_solicitado = 500)

        PARA CADA mensaje EN mensajes.value:
            datos ← normalizar_correo(mensaje, CUENTA_FUENTE)
            hilo ← obtener_o_crear_hilo(mensaje)
            correo ← obtener_o_actualizar_correo(datos, hilo.HiloKey)
            evidencia ← obtener_o_crear_eml(mensaje, correo.ID, hilo.HiloKey, datos.FechaMensaje)
            asociar_evidencia(correo.ID, evidencia, datos)
        FIN PARA
FIN ALGORITMO
```

### 01. Consulta y normalización

```text
FUNCION consultar_correspondencia(cuenta, desde, ordenar_por, limite_solicitado):
    retornar GET /me/messages con:
        receivedDateTime >= desde
        $top = limite_solicitado
        $orderby = receivedDateTime desc
        campos = id, subject, receivedDateTime, sentDateTime,
                 parentFolderId, conversationId, internetMessageId,
                 from, sender, toRecipients, ccRecipients,
                 hasAttachments, isDraft
FIN FUNCION

FUNCION normalizar_correo(mensaje, cuenta):
    Para ← unir direcciones de toRecipients con "; "
    CC ← unir direcciones de ccRecipients con "; "
    Saliente ← minusculas(mensaje.from.emailAddress.address o "") = cuenta

    SI Saliente:
        DireccionMensaje ← "Saliente"
        FechaEnvio ← mensaje.sentDateTime
        FechaRecepcion ← NULO
        FechaMensaje ← FechaEnvio
        CarpetaOrigen ← "Sent Items"
    SINO:
        DireccionMensaje ← "Entrante"
        FechaRecepcion ← mensaje.receivedDateTime
        FechaEnvio ← NULO
        FechaMensaje ← FechaRecepcion
        CarpetaOrigen ← "Mailbox"
    FIN SI

    retornar registro con:
        Title = asunto o "", truncado a 255 caracteres
        MessageId = mensaje.id
        ConversationId = mensaje.conversationId
        InternetMessageId = mensaje.internetMessageId
        Asunto = mensaje.subject
        Remitente = from.address; si es nulo, sender.address
        DestinatariosPara = Para
        DestinatariosCC = CC
        FechaEnvio, FechaRecepcion, FechaMensaje
        DireccionMensaje, CarpetaOrigen
        TieneAdjuntos = mensaje.hasAttachments
        FechaProcesamiento = AHORA_UTC()
        EstadoProcesamiento = "Importado"
FIN FUNCION
```

### 02. Identificación del hilo

```text
FUNCION obtener_o_crear_hilo(mensaje):
    hilo ← buscar primer registro por ConversationId = mensaje.conversationId

    SI hilo no existe:
        hilo ← crear registro(ConversationId, Title truncado)
        HiloKey ← "H-" + FORMATEAR(hilo.ID, 6 dígitos)
        actualizar hilo con HiloKey
        crear carpeta de evidencia HiloKey
    SINO:
        HiloKey ← hilo.HiloKey
    FIN SI

    retornar hilo con HiloKey
FIN FUNCION
```

### 03. Registro del correo

```text
FUNCION obtener_o_actualizar_correo(datos, HiloKey):
    correo ← buscar primer registro por MessageId = datos.MessageId
    datos.HiloKey ← HiloKey

    SI correo no existe:
        datos.FechaImportacion ← AHORA_UTC()
        correo ← crear registro con datos
    SINO:
        datos.FechaImportacion ← correo.FechaImportacion
        actualizar correo con los datos normalizados
    FIN SI

    retornar correo.ID y datos
FIN FUNCION
```

La implementación actual escribe los metadatos incluso si no han cambiado. No utiliza ETag ni comparación de campos para omitir escrituras.

### 04. Preservación EML

```text
FUNCION obtener_o_crear_eml(mensaje, CorreoItemId, HiloKey, FechaMensaje):
    fechaLocal ← convertir FechaMensaje de UTC a hora de Bogotá
    NombreEML ← FORMATEAR(fechaLocal, "yyyy-MM-dd_HHmmss")
                 + "_M-" + FORMATEAR(CorreoItemId, 6 dígitos) + ".eml"

    existente ← buscar primer archivo por nombre exacto NombreEML

    SI existente no existe:
        contenido ← GET /me/messages/{MessageId}/$value
        crear archivo NombreEML con contenido en carpeta HiloKey
    FIN SI

    metadata ← obtener metadatos por ruta HiloKey/NombreEML
    retornar metadata
FIN FUNCION
```

No se descarga de nuevo el EML cuando el nombre ya existe. La búsqueda de existencia de la definición se realiza por nombre de archivo en la biblioteca, no por hash.

### 05. Asociación de evidencia

```text
PROCEDIMIENTO asociar_evidencia(CorreoItemId, metadata, datos):
    actualizacion ← {
        Title: datos.Title,
        TieneAdjuntos: datos.TieneAdjuntos,
        EvidenciaUrl: URL del archivo según metadata,
        EstadoEvidencia: "Completa",
        FechaExportacionEvidencia: metadata.LastModified
    }

    SI datos.TieneAdjuntos = VERDADERO:
        actualizacion.EstadoAdjuntos ← "No determinado"
        actualizacion.InterpretacionEvidencia ← "Preservada · adjuntos no clasificados"
    SINO:
        actualizacion.EstadoAdjuntos ← "Sin adjuntos"
        actualizacion.InterpretacionEvidencia ← "Preservada · sin adjuntos"
    FIN SI

    actualizar registro CorreoItemId con actualizacion
FIN PROCEDIMIENTO
```

## 4. Garantías y límites observables

- El algoritmo busca el hilo por `ConversationId` y el correo por `MessageId` antes de insertar; esto reduce duplicados en ejecuciones normales, pero no acredita una restricción de unicidad transaccional.
- La evidencia utiliza un nombre determinista basado en fecha local e ID interno. Se conserva el EML existente en lugar de sobrescribirlo.
- `FechaImportacion` se preserva al actualizar un correo. `FechaProcesamiento` se vuelve a calcular, por lo que no hay idempotencia estricta de escrituras o versiones de registros.
- El flujo visible consulta una sola respuesta de Graph con `$top=500`; no contiene un bucle de `@odata.nextLink`. Una ventana con más mensajes que los devueltos en esa respuesta puede dejar registros fuera.
- Aunque se consulta `isDraft`, no se observa una exclusión explícita de borradores. La dirección del correo se infiere de `from`, no de una comprobación de carpeta real.
- La evidencia se marca completa después de obtener los metadatos del archivo. El indicador de adjuntos no constituye verificación individual de archivos adjuntos ni comprobación criptográfica de integridad.
- No se observa un módulo independiente de reconciliación, checkpoint, reintento histórico ni reparación de carpetas faltantes de hilos existentes. Los fallos de acciones bloquean las acciones dependientes configuradas para ejecutarse tras éxito.

## 5. Referencia y alcance documental

Base: `trace-correos-code.md`, definición y pseudocódigo disponibles del 8 de octubre de 2026. Las funciones y nombres de etapas de este documento son abstracciones de lectura, no acciones adicionales del flujo. Se omiten direcciones de cuenta, URL institucional, GUID de listas y referencias internas de conexión. No se afirma que este documento represente cambios posteriores que no estén presentes en la fuente revisada.
