# Power Automate: guía de construcción de los 3 flujos

Los flujos trabajan sobre el libro `Monitor_Siniestros.xlsx`. Power Automate (cloud) solo lee y escribe Excel si el archivo está en **OneDrive for Business o SharePoint** y los datos están en **tablas con nombre**, y el libro ya viene así (`tSiniestros`, `tAnalistas`, `tParametrosSLA`…).

| # | Flujo | Disparador | Qué resuelve |
|---|---|---|---|
| 1 | Registro y asignación de siniestros | Nueva respuesta en Microsoft Forms | Elimina el registro manual y reparte la carga por turno rotativo |
| 2 | Alerta diaria de SLA | Programado (lun–vie 08:00) | El jefe recibe cada mañana los casos que ya vencieron |
| 3 | Escalamiento por monto | Rama dentro del flujo 1 | Los siniestros grandes no avanzan sin aprobación |

> Nombres de acciones: van en inglés y, entre paréntesis, como aparecen en la interfaz en español.

---

## 0. Preparación (una vez)

1. **Sube el Excel a OneDrive**: `OneDrive/Portafolio/Monitor_Siniestros.xlsx`.
2. **Fecha de corte "en vivo"**: en la hoja `Parametros`, cambia la celda `B3` (nombre `FechaCorte`) de `15/12/2026` a `=HOY()`. Así `Dias_Habiles` y `Estado_SLA` se calculan contra la fecha real. El dataset viene con una fecha fija para que los números del portafolio sean reproducibles.
3. **Crea el formulario** en Microsoft Forms: *"Reporte de siniestro"*.

   | Pregunta | Tipo | Opciones |
   |---|---|---|
   | N° de póliza | Texto | (formato `POL-000123`) |
   | Ramo | Elección | Vehicular, Salud, Hogar, Vida |
   | Fecha de ocurrencia | Fecha | |
   | Canal | Elección | Web, App, Call Center, Broker, Agencia |
   | Región | Elección | Lima, Arequipa, La Libertad, Piura, Lambayeque, Cusco, Junín |
   | Monto estimado (S/) | Texto, con restricción *Número* | |
   | Descripción | Texto largo | |

4. **Correo del jefe**: usa el tuyo para probar. Los correos de `tAnalistas` son ficticios (`@ejemplo.com`). Para la demo, reemplázalos por tu correo o por alias tuyos (`tucorreo+lucia@…`).

---

## 1. Flujo "Registro y asignación de siniestros"

**Tipo:** Automated cloud flow (Flujo de nube automatizado)
**Trigger:** Microsoft Forms → *When a new response is submitted* (Cuando se envía una respuesta nueva) → formulario "Reporte de siniestro".

### Pasos

1. **Get response details** (Obtener los detalles de la respuesta): mismo formulario, `Response Id` = `List of response notifications Response Id`.

2. **Initialize variable** (Inicializar variable) × 3:
   | Nombre | Tipo | Valor |
   |---|---|---|
   | `vRamo` | String | respuesta *Ramo* |
   | `vMonto` | Float | `float(outputs('Get_response_details')?['body/<id-pregunta-monto>'])` (o elige la respuesta en el contenido dinámico y envuélvela con `float()`) |
   | `vUmbral` | Float | `8000` (igual a `UmbralAprobacion` del Excel) |

3. **List rows present in a table** (Enumerar las filas presentes en una tabla), renómbrala `Listar_analistas`.
   Ubicación OneDrive for Business, archivo `Monitor_Siniestros.xlsx`, tabla `tAnalistas`.

4. **Filter array** (Filtrar matriz), renómbrala `Analistas_del_ramo`:
   - From: `body('Listar_analistas')?['value']`
   - Modo avanzado:
     ```
     @and(equals(item()?['Ramo_Especialidad'], variables('vRamo')), equals(item()?['Activo'], 'Sí'))
     ```

5. **List rows present in a table**, renómbrala `Listar_siniestros`, tabla `tSiniestros`.
   - En *Settings* (Configuración), activa **Pagination** (Paginación) con umbral `10000`. Sin esto solo trae 256 filas.
   - *DateTime Format*: `ISO 8601`.

6. **Filter array**, renómbrala `Siniestros_del_ramo`:
   - From: `body('Listar_siniestros')?['value']`
   - Condición: `item()?['Ramo']` *is equal to* `variables('vRamo')`

7. **Compose** (Redactar), renómbrala `Analista_asignado`. Aplica el **turno rotativo**: el siguiente analista del ramo según cuántos casos ya tiene el ramo.
   ```
   body('Analistas_del_ramo')[mod(length(body('Siniestros_del_ramo')), length(body('Analistas_del_ramo')))]
   ```

8. **Compose**, renómbrala `Nuevo_ID`:
   ```
   concat('SIN-', formatNumber(add(length(body('Listar_siniestros')?['value']), 1), '000000'))
   ```

9. **Add a row into a table** (Agregar una fila a una tabla), tabla `tSiniestros`:
   | Columna | Valor |
   |---|---|
   | ID_Siniestro | `outputs('Nuevo_ID')` |
   | ID_Poliza | respuesta *N° de póliza* |
   | Ramo | `variables('vRamo')` |
   | Fecha_Ocurrencia | `formatDateTime(<respuesta Fecha>, 'yyyy-MM-dd')` |
   | Fecha_Reporte | `formatDateTime(convertFromUtc(utcNow(), 'SA Pacific Standard Time'), 'yyyy-MM-dd')` |
   | Fecha_Cierre | *(vacío)* |
   | Estado | `Reportado` |
   | Canal_Reporte | respuesta *Canal* |
   | Region | respuesta *Región* |
   | ID_Analista | `outputs('Analista_asignado')?['ID_Analista']` |
   | Monto_Reclamado | `variables('vMonto')` |
   | Monto_Pagado | `0` |

   Deja vacías las columnas calculadas (`Analista`, `SLA_Dias`, `Dias_Habiles`, `Estado_SLA`, `Riesgo`, `Requiere_Aprobacion`): **Excel las completa solo** porque son columnas calculadas de la tabla.

10. **Send an email (V2)** (Enviar un correo electrónico (V2)) de Office 365 Outlook, o **Post message in a chat or channel** de Teams:
    - Para: `outputs('Analista_asignado')?['Email']`
    - Asunto: `Nuevo siniestro asignado: @{outputs('Nuevo_ID')} (@{variables('vRamo')})`
    - Cuerpo (HTML):
      ```html
      <p>Hola @{outputs('Analista_asignado')?['Nombre']},</p>
      <p>Se te asignó el siniestro <b>@{outputs('Nuevo_ID')}</b>.</p>
      <ul>
        <li>Ramo: @{variables('vRamo')}</li>
        <li>Póliza: @{<respuesta póliza>}</li>
        <li>Monto estimado: S/ @{formatNumber(variables('vMonto'), 'N2')}</li>
        <li>Canal: @{<respuesta canal>}</li>
      </ul>
      <p>Recuerda: el SLA de este ramo se mide en días hábiles desde hoy.</p>
      ```

11. Continúa con el **Flujo 3** (la condición de monto) dentro de este mismo flujo.

### Prueba
Envía 3 respuestas del ramo *Vehicular*. Deben quedar asignadas a 3 analistas distintos en orden (turno rotativo), y en Excel las columnas calculadas deben aparecer llenas.

---

## 2. Flujo "Alerta diaria de SLA"

**Tipo:** Scheduled cloud flow (Flujo de nube programado)
**Trigger:** *Recurrence* (Periodicidad): frecuencia *Semana*, días lun–vie, a las `8:00`, zona horaria `(UTC-05:00) Bogotá, Lima, Quito`.

### Pasos

1. **List rows present in a table**, renómbrala `Listar_siniestros`, tabla `tSiniestros`, con paginación activa (10000) y DateTime Format `ISO 8601`.

2. **Filter array**, renómbrala `Fuera_de_SLA`. En modo avanzado:
   ```
   @and(equals(item()?['Abierto'], 'Sí'), equals(item()?['Estado_SLA'], 'Fuera de SLA'))
   ```

3. **Select** (Seleccionar), renómbrala `Tabla_alertas`, From: `body('Fuera_de_SLA')`. Asigna:
   | Clave | Valor |
   |---|---|
   | Siniestro | `item()?['ID_Siniestro']` |
   | Ramo | `item()?['Ramo']` |
   | Analista | `item()?['Analista']` |
   | Días hábiles | `item()?['Dias_Habiles']` |
   | SLA | `item()?['SLA_Dias']` |
   | Exceso (días) | `sub(int(item()?['Dias_Habiles']), int(item()?['SLA_Dias']))` |
   | Monto (S/) | `formatNumber(float(item()?['Monto_Reclamado']), 'N2')` |

4. **Create HTML table** (Crear tabla HTML), From: `body('Tabla_alertas')`, columnas *Automatic*.

5. **Condition** (Condición): `length(body('Fuera_de_SLA'))` *is greater than* `0`.

   **Si es verdadero → Send an email (V2)**:
   - Para: correo del jefe
   - Asunto: `⚠ @{length(body('Fuera_de_SLA'))} siniestros fuera de SLA: @{formatDateTime(convertFromUtc(utcNow(),'SA Pacific Standard Time'),'dd/MM/yyyy')}`
   - Cuerpo:
     ```html
     <p>Buenos días. Estos siniestros abiertos ya superaron su SLA:</p>
     @{replace(body('Create_HTML_table'), '<table>', '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Segoe UI;font-size:13px">')}
     <p>Dashboard: (pega aquí el enlace del reporte en Power BI Service)</p>
     ```

   **Si es falso**: no hagas nada, o envía "✅ Sin casos fuera de SLA hoy".

### Extensión opcional (suma puntos): un correo por analista
1. Agrega **List rows present in a table** sobre `tAnalistas` (`Listar_analistas`).
2. **Apply to each** (Aplicar a cada uno) sobre `body('Listar_analistas')?['value']`. Dentro:
   - **Filter array** `Mis_casos`: From `body('Fuera_de_SLA')`, condición `item()?['ID_Analista']` *is equal to* `items('Apply_to_each')?['ID_Analista']`.
   - **Condition** `length(body('Mis_casos'))` > `0` → **Create HTML table** con `Mis_casos` → **Send an email (V2)** a `items('Apply_to_each')?['Email']`.

---

## 3. Escalamiento por monto (rama del flujo 1)

Agrégalo al final del flujo 1.

1. **Condition**: `variables('vMonto')` *is greater than* `variables('vUmbral')`.

2. **Si es verdadero → Start and wait for an approval** (Iniciar y esperar una aprobación) de Approvals:
   - Tipo: *Approve/Reject, First to respond*
   - Título: `Aprobar siniestro @{outputs('Nuevo_ID')} por S/ @{formatNumber(variables('vMonto'),'N2')}`
   - Asignado a: correo del jefe
   - Detalles:
     ```
     Ramo: @{variables('vRamo')}
     Analista: @{outputs('Analista_asignado')?['Nombre']}
     Supera el umbral de S/ @{formatNumber(variables('vUmbral'),'N0')}
     ```

3. **Condition**: `outputs('Start_and_wait_for_an_approval')?['body/outcome']` *is equal to* `Approve`.
   - **Aprobado → Update a row** (Actualizar una fila), tabla `tSiniestros`, *Key Column* `ID_Siniestro`, *Key Value* `outputs('Nuevo_ID')`, y pon `Estado` = `En evaluación`. Avisa al analista por correo para que continúe.
   - **Rechazado → Update a row** con `Estado` = `Rechazado` y `Fecha_Cierre` = `formatDateTime(convertFromUtc(utcNow(),'SA Pacific Standard Time'),'yyyy-MM-dd')`. Incluye el comentario del aprobador: `outputs('Start_and_wait_for_an_approval')?['body/responses'][0]['comments']`.

### Prueba
Envía un siniestro de S/ 12,000. Debe llegarte la aprobación en Outlook o Teams y, al responder, el estado debe cambiar en el Excel.

---

## 4. Bonus: alerta de datos de Power BI → Power Automate

1. Publica el reporte en Power BI Service y **ancla** la tarjeta *Abiertos Fuera SLA* a un panel.
2. En el mosaico del panel: **⋯ → Administrar alertas → + Agregar regla de alerta**. Condición *Por encima de* `15`, frecuencia *Como máximo una vez al día*.
3. En la alerta, elige **"Usar Microsoft Power Automate para desencadenar acciones adicionales"**. Esto crea un flujo con el trigger *When a data driven alert is triggered* (Power BI), y ahí agregas un mensaje de Teams al canal del equipo.

Con esto se cierra el ciclo **dato → indicador → alerta → acción**, que es exactamente lo que pide la vacante.

---

## Errores comunes

| Síntoma | Causa | Solución |
|---|---|---|
| Solo llegan 256 filas | Paginación desactivada | Configuración de la acción → Paginación → 10000 |
| Fechas como `45672` | Formato de fecha serial | En *List rows*, DateTime Format = `ISO 8601` |
| `Estado_SLA` vacío en filas nuevas | Se escribió texto en una columna calculada | No mapear columnas calculadas en *Add a row* |
| "The file is locked" | El Excel está abierto en edición en el escritorio | Ciérralo o trabaja en Excel Online |
| Monto rechazado como texto | Forms devuelve texto | Envolver con `float()` |
