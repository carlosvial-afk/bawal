# Propuesta de Mejoras — Sistema Financiero BAWAL

> **Esto es una propuesta. No se ha modificado ningún archivo.**
> Ningún cambio se aplicará sin tu aprobación explícita. Los códigos de la sección 4 son sugerencias para revisar, no implementaciones.

---

## 1. Diagnóstico

El sistema funciona y hoy entrega cifras correctas. Su arquitectura es sólida en la idea de fondo: **una sola tabla maestra** (`CART_BANCO`, en la hoja `BANCO` de *DATOS BRUTOS MODELO.xlsx*, 1.690 movimientos) que cinco consultas Power Query reparten en Ventas, Gastos, Activos, Financiamiento y el universo del grupo.

Estado actual verificado (filas tras filtros):

| Consulta | Filas | Estado |
|---|---:|---|
| CART_BANCO | 892 | Correcto |
| VENTAS | 102 | Correcto |
| GASTOS | 515 | Correcto |
| ACTIVOS | 208 | Correcto |
| FINANCIAMIENTO | 8 | Correcto |

**Conclusión del diagnóstico:** no hay errores de cálculo activos. Los problemas son de **consistencia, mantenibilidad y completitud**, no de exactitud. Esto es importante porque significa que las mejoras propuestas se pueden aplicar **sin cambiar ninguna cifra actual** (lo verifiqué simulando el rediseño: el resultado es idéntico, delta = 0 en las cuatro consultas). Las inconsistencias son riesgos latentes que conviene cerrar antes de que crezcan los datos.

---

## 2. Problemas encontrados

Ordenados por prioridad. Cada uno indica su impacto real hoy y su riesgo a futuro.

### P1 — Ruta de origen escrita en duro *(prioridad alta)*
Las cinco consultas apuntan a `C:\Users\carlo\...\DATOS BRUTOS MODELO.xlsx`.
- **Impacto hoy:** el modelo solo refresca en ese equipo y usuario.
- **Riesgo:** si cambia el computador, el usuario o la carpeta, el refresco falla en las cinco consultas a la vez.

### P2 — Criterio de filtrado distinto en `VENTAS` *(prioridad alta)*
Cuatro consultas usan una lista cerrada de empresas (inclusión); `VENTAS` en cambio excluye solo `PELAYO UNDURRAGA` y `PERSONAL`.
- **Impacto hoy:** ninguno (ningún centro fuera del grupo tiene ventas).
- **Riesgo:** si mañana se registra una venta en un centro como `SAN JOSE` o `ZENITAL`, entrará a Ventas aunque no pertenezca al grupo, inflando los ingresos.

### P3 — Inconsistencia con el centro "Nuevo" *(prioridad media)*
"Nuevo" está incluido en `CART_BANCO` y `ACTIVOS`, pero excluido en `FINANCIAMIENTO` y `GASTOS`.
- **Impacto hoy:** ninguno (el centro "Nuevo" casi no tiene movimientos).
- **Riesgo:** un mismo movimiento podría contar como activo pero no como gasto según el centro, generando descuadres.

### P4 — Las consultas releen el archivo cinco veces *(prioridad media)*
Cada consulta vuelve a abrir `DATOS BRUTOS MODELO.xlsx` de forma independiente; no se apoyan en `CART_BANCO`.
- **Impacto hoy:** refresco más lento y cinco copias del mismo paso de lectura/tipado.
- **Riesgo:** cualquier cambio en el origen hay que replicarlo en cinco lugares; fácil olvidar uno.

### P5 — Conversión de tipos desigual *(prioridad media)*
`FINANCIAMIENTO` y `GASTOS` no aplican `TransformColumnTypes`; las demás sí.
- **Riesgo:** comparaciones o sumas inconsistentes (texto vs número/fecha) según la consulta.

### P6 — Valor con espacio final: `"VENTA"` vs `"VENTA "` *(prioridad media)*
Existen ambos valores en `CUENTA CONTABLE`. `VENTAS` ya contempla los dos, pero es un parche.
- **Riesgo:** otro filtro futuro que solo busque `"VENTA"` dejaría fuera las `"VENTA "`.

### P7 — Movimientos sin clasificar en el origen *(prioridad alta para conciliación)*
De las 1.690 filas maestras, **520 no tienen `CUENTA CONTABLE`** y **579 no tienen `UNIDAD DE NEGOCIOS`**.
- **Impacto hoy:** esas filas no entran a ninguna vista clasificada; rompen la regla del Bloque 3 de `ECUACIONES` ("la diferencia debe tender a 0").
- **Riesgo:** la conciliación nunca cuadra del todo mientras existan estos huecos.

### P8 — Error de fórmula `#VALUE!` en `ECUACIONES!A129` *(prioridad baja)*
En la sección de cuentas por cobrar. Conviene revisar esa celda.

---

## 3. Recomendaciones

| # | Recomendación | Resuelve | Esfuerzo | Cambia cifras |
|---|---|---|---|---|
| R1 | Parametrizar la ruta de origen (parámetro `RutaOrigen`) | P1 | Bajo | No |
| R2 | Crear una lista única de empresas (`Empresas`) y usarla en todas las consultas | P2, P3 | Bajo | No¹ |
| R3 | Encadenar las consultas: hacer que VENTAS/GASTOS/ACTIVOS/FINANCIAMIENTO partan de `CART_BANCO` | P4, P5 | Medio | No¹ |
| R4 | Normalizar texto con `Text.Trim` en columnas clave del origen | P6 | Bajo | No¹ |
| R5 | Agregar una consulta de control `CONTROL_SIN_CLASIFICAR` que liste los movimientos del grupo sin cuenta o sin unidad | P7 | Bajo | Agrega vista² |
| R6 | Revisar y corregir la fórmula de `ECUACIONES!A129` | P8 | Bajo | No |
| R7 | Definir formalmente si "Nuevo" pertenece al grupo (decisión de negocio) | P3 | Decisión | Depende |

¹ Verificado: con los datos actuales el resultado es idéntico (delta = 0).
² No altera las cuatro consultas existentes; solo añade una herramienta de diagnóstico.

**Decisión que necesito de ti (R7):** ¿el centro de costos "Nuevo" pertenece al grupo de empresas o no? La propuesta de código lo incluye (igual que `CART_BANCO` y `ACTIVOS` hoy). Si decides excluirlo, basta quitarlo de una sola lista.

---

## 4. Código Power Query sugerido

> Sugerencias para revisión. No aplicar sin tu aprobación. El diseño es **una base + cuatro vistas que la referencian**, con ruta y lista de empresas parametrizadas.

### 4.1 Parámetro `RutaOrigen` (nuevo)
Crear en Power Query → *Administrar parámetros*:
- Nombre: `RutaOrigen`
- Tipo: Texto
- Valor actual: `C:\Users\carlo\OneDrive\Documentos\CARLOS VIAL\FINANZAS\MODELO FINANCIERO\DATOS BRUTOS MODELO.xlsx`

Así la ruta se cambia en **un solo lugar** y, si el archivo se mueve a una carpeta compartida, se actualiza una vez.

### 4.2 Consulta `Empresas` (nueva — lista única de centros del grupo)
```m
let
    Empresas = {
        "BASE EL CLARO, UOZI",
        "BASE PUNTA ARENAS",
        "BAWAL",
        "Nuevo",          // ← quitar esta línea si "Nuevo" NO pertenece al grupo (ver R7)
        "UOZI",
        "VIENTO SUR"
    }
in
    Empresas
```

### 4.3 Consulta `CART_BANCO` (base — lee el archivo UNA vez y tipa columnas)
```m
let
    Origen = Excel.Workbook(File.Contents(RutaOrigen), null, true),
    Tabla  = Origen{[Item = "CART_BANCO", Kind = "Table"]}[Data],

    // Normalización de texto (resuelve "VENTA" vs "VENTA ")
    Normalizado = Table.TransformColumns(Tabla, {
        {"CENTRO DE COSTOS",   each Text.Trim(_ ?? ""), type text},
        {"CUENTA CONTABLE",    each Text.Trim(_ ?? ""), type text},
        {"UNIDAD DE NEGOCIOS", each Text.Trim(_ ?? ""), type text},
        {"TIPO MOVIMIENTO",    each Text.Trim(_ ?? ""), type text}
    }),

    // Tipado de columnas UNA sola vez (heredado por todas las vistas)
    Tipos = Table.TransformColumnTypes(Normalizado, {
        {"FECHA", type date}, {"AÑO", Int64.Type}, {"MES", Int64.Type},
        {"MONTO", Int64.Type}, {"CARGO/ABONO", type text}, {"CENTRO DE COSTOS", type text},
        {"CODIGO 1", type text}, {"CUENTA CONTABLE", type text}, {"DESCRIPCION MOVIMIENTO", type any},
        {"DETALLE", type text}, {"PAGADO PROVEEDOR", type any}, {"PROVEEDOR /CLIENTE", type text},
        {"REEMBOLSADO UOZI", type text}, {"RENDICION UOZI", type text}, {"RENDIDO PROVEEDOR", type text},
        {"SUCURSAL", type text}, {"TIPO MOVIMIENTO", type text}, {"UNIDAD DE NEGOCIOS", type text},
        {"Columna1", type any}
    }),

    // Universo del grupo: empresas incluidas y unidades antiguas/personales excluidas
    FiltroEmpresas = Table.SelectRows(Tipos, each List.Contains(Empresas, [CENTRO DE COSTOS])),
    FiltroUnidad   = Table.SelectRows(FiltroEmpresas, each
                        not List.Contains({"ANTIGUO", "FLOTA PERSONAL"}, [UNIDAD DE NEGOCIOS]))
in
    FiltroUnidad
```

### 4.4 Consulta `VENTAS` (referencia a `CART_BANCO`)
```m
let
    Origen = CART_BANCO,
    Filtro = Table.SelectRows(Origen, each
                List.Contains({"INGRESO", "VENTA"}, [CUENTA CONTABLE]))
in
    Filtro
```
*(Ya no hace falta el valor `"VENTA "` porque el `Text.Trim` de la base lo normaliza. También queda alineada con el universo de empresas, resolviendo P2.)*

### 4.5 Consulta `GASTOS` (referencia a `CART_BANCO`)
```m
let
    Origen = CART_BANCO,
    Filtro = Table.SelectRows(Origen, each
                List.Contains({"COMISIONES", "CUENTA POR COBRAR", "GASTOS"}, [CUENTA CONTABLE]))
in
    Filtro
```

### 4.6 Consulta `ACTIVOS` (referencia a `CART_BANCO`)
```m
let
    Origen = CART_BANCO,
    Filtro = Table.SelectRows(Origen, each
                [CUENTA CONTABLE] = "ACTIVO FIJO"
                and List.Contains({"ACTIVO", "REMODELACION"}, [TIPO MOVIMIENTO]))
in
    Filtro
```

### 4.7 Consulta `FINANCIAMIENTO` (referencia a `CART_BANCO`)
```m
let
    Origen = CART_BANCO,
    Filtro = Table.SelectRows(Origen, each [CUENTA CONTABLE] = "FINANCIAMIENTO")
in
    Filtro
```

### 4.8 Consulta `CONTROL_SIN_CLASIFICAR` (nueva — diagnóstico, opcional)
Lista los movimientos del grupo que **no tienen cuenta o no tienen unidad**, para cerrar la brecha del Bloque 3.
```m
let
    Origen = CART_BANCO,
    SinClasificar = Table.SelectRows(Origen, each
        ([CUENTA CONTABLE] = null or [CUENTA CONTABLE] = "")
        or ([UNIDAD DE NEGOCIOS] = null or [UNIDAD DE NEGOCIOS] = ""))
in
    SinClasificar
```
*(No reemplaza nada; es una hoja extra de control para revisión periódica.)*

---

## 5. Plan de implementación

Por fases, de menor a mayor riesgo. **Cada fase requiere tu aprobación antes de ejecutarse** y se trabaja siempre sobre una **copia** del archivo.

### Fase 0 — Preparación (antes de tocar nada)
- Hacer copia de seguridad de los tres archivos.
- Anotar las cifras actuales como línea base: CART_BANCO 892 · VENTAS 102 · GASTOS 515 · ACTIVOS 208 · FINANCIAMIENTO 8.
- Tu decisión sobre R7 ("Nuevo" dentro o fuera del grupo).

### Fase 1 — Parametrizar la ruta (R1, bajo riesgo)
- Crear el parámetro `RutaOrigen` y reemplazar la ruta literal en las cinco consultas.
- Refrescar y confirmar que las cinco cifras siguen iguales.

### Fase 2 — Lista única de empresas (R2, R3 parcial)
- Crear la consulta `Empresas`.
- Reescribir `CART_BANCO` como base (sección 4.3) con la lista y la normalización de texto.
- Refrescar y verificar que `CART_BANCO` mantiene 892 filas.

### Fase 3 — Encadenar las vistas (R3, R4, R5)
- Reescribir `VENTAS`, `GASTOS`, `ACTIVOS` y `FINANCIAMIENTO` para que referencien `CART_BANCO`.
- Refrescar y **verificar cifra por cifra** contra la línea base (deben dar 102 / 515 / 208 / 8).

### Fase 4 — Control de completitud (R5/CONTROL, P7)
- Agregar `CONTROL_SIN_CLASIFICAR`.
- Usarla para ir clasificando las 520/579 filas sin cuenta/unidad en el origen (trabajo de datos, gradual).

### Fase 5 — Limpieza fiscal y conciliación (P8, Bloque 6)
- Corregir `ECUACIONES!A129`.
- Cruzar `VENTAS`/`GASTOS` con el `LIBRO COMPRAS VENTAS SII` para el control de IVA.

### Criterio de aceptación de cada fase
Una fase se da por buena solo si, tras refrescar, **las cuatro cifras clave coinciden con la línea base** (salvo que tú apruebes explícitamente un cambio, como excluir "Nuevo").

---

### Resumen de lo que necesito de ti para avanzar
1. Aprobación para preparar una **copia** y empezar por la Fase 1.
2. Tu decisión sobre **R7** (centro "Nuevo": ¿dentro o fuera del grupo?).
3. Confirmar si quieres incluir la consulta de control `CONTROL_SIN_CLASIFICAR` desde ya.

Nada de lo anterior se aplica hasta que me lo confirmes.
