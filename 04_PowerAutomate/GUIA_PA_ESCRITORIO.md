# Flujos en Power Automate para escritorio (sin cuenta de trabajo)

Versión local de los flujos de [GUIA_FLUJOS.md](GUIA_FLUJOS.md). Usa **Power Automate para escritorio** (gratis en Windows 11, con cuenta personal de Microsoft) y el Excel del proyecto.

## Forma rápida

Los dos flujos se pueden pegar directamente desde los archivos `.txt` de la carpeta `pad/`:
- `pad/01_alerta_sla.txt` → Flujo A (alerta SLA).
- `pad/02_registrar_siniestro.txt` → Flujo B (registro de siniestro).

Para pegarlos: abre el `.txt`, copia todo, y en el diseñador de Power Automate para escritorio usa **Ctrl+V** (modo **Secuencia**, **Power Fx apagado**, retardo de ejecución **0**).

La versión de `02_registrar_siniestro.txt` tiene dos diferencias respecto a la guía manual:
- Cuenta los siniestros del ramo con una fórmula **COUNTIF** de Excel (en vez de recorrer las 3,600 filas en PAD).
- Escribe las fechas en formato `yyyy-MM-dd` para que Excel las guarde como fecha.

La guía manual de abajo sirve para entender cada paso o para armar el flujo a mano. En el Flujo B, la versión `.txt` es la recomendada.

| Flujo en la nube (GUIA_FLUJOS.md) | Equivalente en escritorio (esta guía) |
|---|---|
| Flujo 2: alerta diaria de SLA por correo | **Flujo A:** genera un reporte HTML de casos fuera de SLA (y opcionalmente lo envía por Outlook) |
| Flujo 1: Forms → Excel con asignación rotativa | **Flujo B:** formulario de escritorio → nueva fila en `tSiniestros` con analista asignado por turno |
| Flujo 3: aprobación de montos altos | **Flujo B, paso 10:** si el monto supera S/ 8,000, pide aprobar o rechazar antes de registrar |

---

## Preparación (una sola vez)

1. Crea la carpeta `04_PowerAutomate\salidas`.
2. Copia `02_Excel\Monitor_Siniestros.xlsx` a `02_Excel\Monitor_Siniestros_demo.xlsx`.
   - El **Flujo B escribe** en el Excel. Usa la copia para no cambiar las cifras del dashboard.
3. Abre Power Automate → **Nuevo flujo**.

**Cómo leer esta guía:**
- Los nombres en **negrita** son acciones: búscalas en el cuadro de búsqueda del panel *Acciones* y arrástralas.
- Lo que va entre `%...%` son variables o expresiones; escríbelo tal cual.
- Ruta base usada abajo: `C:\CHAMBA\Proyectos\monitor-siniestros`. Cámbiala si moviste la carpeta.
- PAD usa `%` para variables: **no escribas un `%` suelto** en textos (si lo necesitas, escribe `%%`).

---

## Flujo A: "Alerta SLA diaria"

Objetivo: leer todos los siniestros, quedarse con los **abiertos fuera de SLA** y armar un reporte.
Resultado esperado con los datos del proyecto: **20 casos**.

### Leer el Excel

1. **Iniciar Excel**
   - Iniciar Excel: *y abrir el documento siguiente*
   - Ruta: `C:\CHAMBA\Proyectos\monitor-siniestros\02_Excel\Monitor_Siniestros.xlsx`
   - Hacer visible la instancia: **No** · Abrir como solo lectura: **Sí**
   - Variable generada: `ExcelInstance`
2. **Establecer la hoja de cálculo de Excel activa** → por nombre: `Siniestros`
3. **Leer de la hoja de cálculo de Excel**
   - Recuperar: *Valores de todas las celdas disponibles en la hoja de cálculo*
   - Opciones avanzadas → *La primera línea del rango contiene nombres de columna*: **Sí**
   - Variable generada: `ExcelData`
4. **Cerrar Excel** → *No guardar el documento*

### Filtrar los casos

5. **Establecer variable** `Total` = `0`
6. **Establecer variable** `Filas` = `%''%` (texto vacío)
7. **Para cada** `CurrentItem` en `%ExcelData%`
   - 7.1 **Si** `%CurrentItem['Abierto']%` *es igual a* `Sí`
     - 7.2 **Si** `%CurrentItem['Estado_SLA']%` *es igual a* `Fuera de SLA`
       - **Aumentar variable** `Total` en `1`
       - **Establecer variable** `Filas` =
         ```
         %Filas%<tr><td>%CurrentItem['ID_Siniestro']%</td><td>%CurrentItem['Ramo']%</td><td>%CurrentItem['Analista']%</td><td>%CurrentItem['Dias_Habiles']%</td><td>%CurrentItem['SLA_Dias']%</td><td>%CurrentItem['Monto_Reclamado']%</td></tr>
         ```
     - Fin (Si)
   - Fin (Si)
8. Fin (Para cada)

> Las dos **Si** anidadas equivalen al *Filter array* del flujo en la nube.

### Armar y guardar el reporte

9. **Obtener la fecha y hora actuales** → `CurrentDateTime`
10. **Convertir fecha y hora en texto** → formato personalizado `yyyyMMdd` → renombra la variable a `Hoy`
11. **Establecer variable** `Html` =
    ```
    <html><head><meta charset="utf-8"></head><body style="font-family:Segoe UI">
    <h2>Alerta SLA - Monitor de siniestros</h2>
    <p>Casos abiertos fuera de SLA: <b>%Total%</b></p>
    <table border="1" cellpadding="4" style="border-collapse:collapse">
    <tr style="background:#0B3C5D;color:white"><th>ID</th><th>Ramo</th><th>Analista</th><th>Días hábiles</th><th>SLA</th><th>Monto</th></tr>
    %Filas%
    </table></body></html>
    ```
12. **Escribir texto en archivo**
    - Ruta: `C:\CHAMBA\Proyectos\monitor-siniestros\04_PowerAutomate\salidas\Alerta_SLA_%Hoy%.html`
    - Texto: `%Html%` · Si el archivo existe: *Sobrescribir* · Codificación: **UTF-8**
13. **Si** `%Total%` *mayor que* `0`
    - **Mostrar mensaje**: `Hay %Total% siniestros abiertos fuera de SLA. Se generó el reporte del día.`
    - **Ejecutar aplicación** → ruta del HTML del paso 12 (se abre en el navegador)
14. Fin (Si)

### Opcional: enviar por Outlook

Solo si tienes **Outlook clásico** de escritorio configurado.
- **Iniciar Outlook** → **Enviar mensaje de correo electrónico a través de Outlook**
  - Para: tu propio correo · Asunto: `Alerta SLA %Hoy% - %Total% casos`
  - Cuerpo: `%Html%` · *El cuerpo es HTML*: **Sí**
- Sin Outlook clásico, el HTML generado cumple la misma función para la demo.

### Probar

- Ejecuta (▶). El mensaje debe decir **20** casos y el HTML debe listar 20 filas.
- Si sale 0: revisa que el texto de las condiciones sea exactamente `Sí` (con tilde) y `Fuera de SLA`.

---

## Flujo B: "Registrar siniestro"

> **Recomendado:** pega la versión `pad/02_registrar_siniestro.txt` (ver *Forma rápida* arriba). Usa COUNTIF y fechas `yyyy-MM-dd`. Los pasos de abajo son la versión manual de referencia.

Objetivo: capturar un siniestro nuevo, asignarlo por turno a un analista del ramo, pedir aprobación si el monto es alto y escribirlo en la tabla.

### Capturar los datos

1. **Mostrar cuadro de diálogo Seleccionar de la lista**
   - Título: `Nuevo siniestro` · Lista (una por línea): `Vehicular`, `Salud`, `Hogar`, `Vida`
   - Renombra `SelectedItem` → `Ramo`
2. **Mostrar cuadro de diálogo de entrada**
   - Mensaje: `Monto reclamado (S/)` · renombra `UserInput` → `MontoTexto`
3. **Convertir texto en número** → `%MontoTexto%` → renombra a `Monto`
4. **Mostrar cuadro de diálogo de entrada**
   - Mensaje: `ID de póliza` · Valor predeterminado: `POL-000280` · renombra a `Poliza`
5. **Mostrar cuadro de diálogo Seleccionar de la lista**
   - Lista: `Web`, `Call Center`, `Broker`, `Agencia`, `App` · renombra a `Canal`
6. **Mostrar cuadro de diálogo Seleccionar de la lista**
   - Lista: `Lima`, `Arequipa`, `La Libertad`, `Piura`, `Cusco`, `Lambayeque`, `Junín` · renombra a `Region`

### Leer el Excel

7. **Iniciar Excel** → abrir `...\02_Excel\Monitor_Siniestros_demo.xlsx`
   - Visible: **Sí** (se ve bien en la demo) · Solo lectura: **No**
8. Fecha del sistema (simulada):
   - **Establecer la hoja de cálculo de Excel activa** → `Parametros`
   - **Leer de la hoja de cálculo de Excel** → *Valor de una sola celda*, columna `B`, fila `3` → renombra a `FechaHoy`
   - Es la fecha de corte del proyecto (15/12/2026). Así el caso nuevo tiene 0 días hábiles y no queda con días negativos.
9. Analistas del ramo:
   - **Establecer hoja activa** → `Analistas` · **Leer de la hoja** (todas las celdas, primera línea con nombres) → renombra a `Analistas`
   - **Crear nueva lista** → renombra a `ListaAnalistas`
   - **Para cada** `CurrentItem` en `%Analistas%`
     - **Si** `%CurrentItem['Ramo_Especialidad']%` = `%Ramo%`
       - **Si** `%CurrentItem['Activo']%` = `Sí`
         - **Agregar elemento a la lista** → `%CurrentItem['ID_Analista']%` en `%ListaAnalistas%`
   - Fin, Fin, Fin
10. Siniestros previos del ramo:
    - **Establecer hoja activa** → `Siniestros` · **Leer de la hoja** (todas, con nombres) → renombra a `Siniestros`
    - **Establecer variable** `ConteoRamo` = `0`
    - **Para cada** `CurrentItem` en `%Siniestros%`
      - **Si** `%CurrentItem['Ramo']%` = `%Ramo%` → **Aumentar variable** `ConteoRamo` en `1`
    - Fin

### Asignar por turno (round-robin)

Equivale a `mod(conteo, número de analistas)` del flujo en la nube.

11. **Truncar número** → número `%ConteoRamo / ListaAnalistas.Count%`, operación *Obtener parte entera* → renombra a `Vueltas`
12. **Establecer variable** `Indice` = `%ConteoRamo - Vueltas * ListaAnalistas.Count%`
13. **Establecer variable** `AnalistaAsignado` = `%ListaAnalistas[Indice]%`

### Nuevo ID

14. **Establecer variable** `Numero` = `%Siniestros.RowsCount + 1%`
15. **Rellenar texto** → texto `%Numero%`, rellenar con `0`, longitud total `6`, a la izquierda → renombra a `NumeroTexto`
16. **Establecer variable** `IdNuevo` = `SIN-%NumeroTexto%` (el primero será `SIN-003601`)

### Aprobación de montos altos

17. **Establecer variable** `Estado` = `Reportado`
18. **Si** `%Monto%` *mayor que* `8000`
    - **Mostrar cuadro de diálogo Seleccionar de la lista**
      - Título: `Aprobación requerida: %IdNuevo% por S/ %Monto%`
      - Lista: `Aprobar`, `Rechazar` · renombra a `Decision`
    - **Si** `%Decision%` = `Aprobar` → **Establecer variable** `Estado` = `En evaluación`
    - **De lo contrario** → **Establecer variable** `Estado` = `Observado`
    - Fin
19. Fin (Si)

> Se usa una lista en vez de un mensaje con botones porque así el valor (`Aprobar`/`Rechazar`) no depende del idioma de Windows.

### Escribir en la tabla

20. **Obtener la primera columna o fila libre de la hoja de cálculo de Excel** → `FirstFreeRow`
21. Escribe una fila con 12 valores (columnas A a L). Opción simple: 12 acciones **Escribir en la hoja de cálculo de Excel**, con *Escribir en: Celda especificada*, fila `%FirstFreeRow%`:

| Columna | Valor |
|---|---|
| A ID_Siniestro | `%IdNuevo%` |
| B ID_Poliza | `%Poliza%` |
| C Ramo | `%Ramo%` |
| D Fecha_Ocurrencia | `%FechaHoy%` |
| E Fecha_Reporte | `%FechaHoy%` |
| F Fecha_Cierre | *(no escribir nada)* |
| G Estado | `%Estado%` |
| H Canal_Reporte | `%Canal%` |
| I Region | `%Region%` |
| J ID_Analista | `%AnalistaAsignado%` |
| K Monto_Reclamado | `%Monto%` |
| L Monto_Pagado | `0` |

> Al escribir justo debajo de la tabla, Excel **amplía `tSiniestros` sola** y completa las columnas calculadas (Analista, Abierto, SLA, Riesgo, Requiere_Aprobacion). Esto se probó sobre una copia del archivo.

22. **Cerrar Excel** → *Guardar documento*
23. **Mostrar mensaje**: `Registrado %IdNuevo% (%Ramo%) asignado a %AnalistaAsignado%. Estado: %Estado%.`

### Probar

- Registra un siniestro **Vehicular** de `1500`: debe asignarse sin pedir aprobación.
- Registra otro **Vehicular** de `12000`: debe aparecer la aprobación y el analista debe ser el **siguiente** del turno.
- Abre la copia demo: las filas nuevas están al final de `Siniestros`, con las columnas calculadas llenas.

---

## Qué mostrar en la entrevista o el portafolio

- Captura del diseñador de cada flujo (la lista de acciones completa).
- Captura del mensaje "Hay 20 siniestros..." y del HTML generado.
- Captura de la aprobación y de las filas nuevas en Excel.
- Explicación corta: *"La versión en la nube usa Forms, Approvals y Outlook 365. Como no tenía cuenta de trabajo, implementé la misma lógica en Power Automate para escritorio: filtro de SLA, asignación rotativa con módulo y aprobación por umbral."*

## Errores comunes

| Síntoma | Causa probable | Solución |
|---|---|---|
| `Total` queda en 0 | Texto de la condición distinto (`Si` sin tilde, espacios) | Escribe `Sí` y `Fuera de SLA` exactos |
| Error "column not found" en `CurrentItem['...']` | No marcaste *La primera línea contiene nombres de columna* | Actívalo en **Leer de la hoja** |
| El HTML muestra caracteres raros | Archivo guardado sin UTF-8 | Codificación **UTF-8** en **Escribir texto en archivo** |
| Error al escribir: archivo bloqueado | El Excel demo está abierto en otra ventana | Ciérralo antes de ejecutar el Flujo B |
| Error de índice en `ListaAnalistas[Indice]` | Ramo sin analistas activos | Revisa la hoja Analistas (columna Activo) |
| Un `%` en un texto rompe el flujo | PAD lo toma como variable | Escribe `%%` |
