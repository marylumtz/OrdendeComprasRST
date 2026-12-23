# OCXRST - Documentación completa del sistema

**Sistema:** Orden de Compras RST (OCXRST)  
**Tipo:** Aplicación de escritorio Java  
**Fecha de actualización:** 18 de diciembre de 2026  
**Versión del proyecto:** `1.0-SNAPSHOT`  
**Responsable:** Maria Luisa Martinez  
**Estado:** En desarrollo operativo

---

## 1. Objetivo del sistema

OCXRST permite administrar el ciclo de compras y el control básico de inventario de la
empresa:

- Inicio de sesión y control de usuario.
- Registro y seguimiento de órdenes de compra.
- Administración de proveedores.
- Administración de usuarios.
- Catálogo y existencias de inventario.
- Recepción de mercancía.
- Control de productos serializados.
- Registro de garantía por número de serie.
- Generación y visualización de documentos PDF.
- Registro de actividades y movimientos.
- Gestión de tareas, términos y condiciones y documentos adjuntos.

La aplicación utiliza archivos Excel como almacenamiento local y una interfaz gráfica
con Java Swing.

---

## 2. Tecnologías y dependencias

| Elemento | Tecnología |
|---|---|
| Lenguaje | Java 17 |
| Interfaz | Java Swing |
| Construcción | Maven |
| Persistencia | Archivos Excel `.xlsx` |
| Excel | Apache POI |
| PDF | iText 7 |
| Calendarios | JCalendar (`JDateChooser`) |
| Layout | NetBeans AbsoluteLayout |
| Look and Feel | Nimbus y estilos propios |
| Registro | `java.util.logging` |
| Codificación | UTF-8 |

El proyecto se construye con el archivo [pom.xml](./pom.xml). La compilación validada
durante los últimos cambios es:

```powershell
$env:JAVA_HOME='C:\Program Files\Java\jdk-17'
.\mvnw.cmd -q -DskipTests compile
```

---

## 3. Estructura principal

```text
OrdendeComprasRST/
├── data/
│   ├── BASES/                  Archivos Excel de operación
│   └── RECURSOS/               Archivos auxiliares y adjuntos
├── src/
│   ├── main/java/com/mycompany/ocxrst/
│   │   ├── config/             Configuración y rutas
│   │   ├── model/              Modelos de dominio
│   │   ├── reporting/          Generación de PDF
│   │   ├── repository/         Lectura y escritura de Excel
│   │   ├── service/            Reglas y servicios de aplicación
│   │   ├── ui/                 Ventanas y paneles Swing
│   │   ├── util/               Estilos, imágenes e iconos
│   │   ├── validation/         Validaciones de formularios
│   │   └── vistas/             Formularios NetBeans
│   └── test/java/              Pruebas automatizadas
├── pom.xml
└── DOCUMENTACION_COMPLETA_OCXRST.md
```

La resolución de rutas se centraliza en [AppConfig.java](./src/main/java/com/mycompany/ocxrst/config/AppConfig.java).
Esto permite localizar los archivos de datos desde la carpeta del proyecto sin
duplicar rutas en las pantallas.

---

## 4. Flujo general de la aplicación

```text
INICIARSESION
      |
      v
PRINCIPAL
  |       |        |          |
  v       v        v          v
Órdenes  Proveedores Usuarios Inventarios
  |          |         |         |
  |          |         |         +-- Productos y existencias
  |          |         |         +-- Entradas y salidas
  |          |         |         +-- Series y garantías
  |          |         |
  |          +---------+-- Recepción de mercancía
  |
  +-- PDF, firmas, pagos, anexos y seguimiento
```

La sesión actual se mantiene mediante [SesionActual.java](./src/main/java/com/mycompany/ocxrst/service/SesionActual.java).
El usuario autenticado se utiliza para registrar operaciones, actividades y
recepciones.

---

## 5. Módulos funcionales

### 5.1 Inicio de sesión

Archivo principal: [INICIARSESION.java](./src/main/java/com/mycompany/ocxrst/ui/INICIARSESION.java)

Funciones:

- Captura de usuario y contraseña.
- Validación contra `USUARIOS.xlsx`.
- Carga del nombre del usuario autenticado.
- Inicio de la pantalla principal.
- Manejo de foco y selección de texto.
- Carga de imágenes e iconos del formulario.

El acceso se apoya en [AutenticacionService.java](./src/main/java/com/mycompany/ocxrst/service/AutenticacionService.java).

### 5.2 Pantalla principal

Archivo: [PRINCIPAL.java](./src/main/java/com/mycompany/ocxrst/ui/PRINCIPAL.java)

Centraliza el acceso a los módulos y presenta información resumida del sistema,
incluyendo actividades, alertas, tareas y estados de órdenes.

### 5.3 Órdenes de compra

Archivo principal: [ORDENCOMPRA.java](./src/main/java/com/mycompany/ocxrst/ui/ORDENCOMPRA.java)

Funciones implementadas:

- Creación y edición de órdenes.
- Generación de folios.
- Selección de proveedor con búsqueda.
- Selección de productos desde inventario.
- Cálculo de subtotal, IVA, descuentos y total.
- Captura de moneda, CFDI, forma y método de pago.
- Fechas de documento, entrega y pago.
- Firmas y estados de autorización.
- Búsqueda, actualización y cancelación.
- Generación de PDF.
- Visualización de documentos PDF.
- Consulta de recepción asociada a la orden.

Componentes relacionados:

- [OrdenCompraRepository.java](./src/main/java/com/mycompany/ocxrst/repository/OrdenCompraRepository.java)
- [CalculoOrdenService.java](./src/main/java/com/mycompany/ocxrst/service/CalculoOrdenService.java)
- [PDFORDENCOMPRA.java](./src/main/java/com/mycompany/ocxrst/reporting/PDFORDENCOMPRA.java)
- [VisorPDF.java](./src/main/java/com/mycompany/ocxrst/ui/VisorPDF.java)

### 5.4 Proveedores

Archivo principal: [PROVEEDORES.java](./src/main/java/com/mycompany/ocxrst/ui/PROVEEDORES.java)

Funciones:

- Alta, edición, búsqueda y desactivación de proveedores.
- Validación de RFC y datos obligatorios.
- Gestión de documentos adjuntos.
- Registro de firmas y autorizaciones.
- Consulta de órdenes relacionadas.
- Registro de pagos y abonos.
- Registro de incidencias y devoluciones.
- Recepción de mercancía.
- Captura y consulta de números de serie.
- Captura y edición de vencimiento de garantía.

La generación de documentos de alta de proveedor se realiza con
[PDFALTAProveedor.java](./src/main/java/com/mycompany/ocxrst/reporting/PDFALTAProveedor.java).

### 5.5 Usuarios

Archivo principal: [USUARIOS.java](./src/main/java/com/mycompany/ocxrst/ui/USUARIOS.java)

Funciones:

- Registro y edición de usuarios.
- Búsqueda y desactivación.
- Datos personales y laborales.
- Firma para documentos.
- Validación de información.
- Persistencia en `USUARIOS.xlsx`.

### 5.6 Inventarios

Archivos principales:

- [INVENTARIOS.java](./src/main/java/com/mycompany/ocxrst/ui/INVENTARIOS.java)
- [ALTAPRODUCTO.java](./src/main/java/com/mycompany/ocxrst/ui/ALTAPRODUCTO.java)
- [InventarioRepository.java](./src/main/java/com/mycompany/ocxrst/repository/InventarioRepository.java)

Funciones:

- Alta y edición de productos.
- Código, SKU, descripción, unidad, categoría y marca.
- Precio unitario, cantidad y stock mínimo.
- Observaciones e imagen del producto.
- Estado activo.
- Indicador `REQUIERE_SERIE`.
- Consulta de existencias.
- Entradas y salidas manuales.
- Historial de movimientos.
- Actualización de stock por recepción.
- Consulta de series por producto.

### 5.7 Entradas y salidas manuales

Archivo: [ENTRADAINVENTARIO.java](./src/main/java/com/mycompany/ocxrst/ui/ENTRADAINVENTARIO.java)

Permite:

- Buscar por código, descripción o SKU.
- Agregar productos a una operación.
- Acumular cantidades del mismo producto.
- Editar cantidad y costo.
- Eliminar renglones con Suprimir.
- Validar existencias en salidas.
- Actualizar el catálogo.
- Registrar movimiento y actividad.

Los movimientos se guardan en `MOVIMIENTOSINVENTARIO.xlsx`.

### 5.8 Mesa de trabajo y tareas

Archivos:

- [MESATRABAJO.java](./src/main/java/com/mycompany/ocxrst/ui/MESATRABAJO.java)
- [NUEVATAREA.java](./src/main/java/com/mycompany/ocxrst/ui/NUEVATAREA.java)
- [TareaRepository.java](./src/main/java/com/mycompany/ocxrst/repository/TareaRepository.java)

Permite crear, editar, consultar y dar seguimiento a tareas con:

- Título y descripción.
- Tipo, estado y prioridad.
- Responsable.
- Fechas de inicio y vencimiento.
- Folio relacionado.
- Observaciones.
- Adjuntos.

### 5.9 Términos y condiciones

Archivo: [TERMINOS.java](./src/main/java/com/mycompany/ocxrst/ui/TERMINOS.java)

Permite visualizar y editar el contenido de términos y condiciones almacenado en
los recursos de la aplicación.

### 5.10 Adjuntos y solicitud de ayuda

Archivos:

- [ADJUNTOS.java](./src/main/java/com/mycompany/ocxrst/ui/ADJUNTOS.java)
- [SOLICITUDAYUDA.java](./src/main/java/com/mycompany/ocxrst/ui/SOLICITUDAYUDA.java)

Estos módulos apoyan el almacenamiento de documentos y el registro de solicitudes
relacionadas con la operación.

---

## 6. Control de productos serializados

### 6.1 Configuración del producto

En el alta o edición de productos se agregó el indicador:

```text
REQUIERE_SERIE
```

El valor se almacena en `INVENTARIOS.xlsx`. Los valores `1`, `SI` o equivalentes
indican que el producto requiere números de serie. Los valores `0`, `NO` o `FALSE`
indican que no los requiere.

Los productos que no requieren serie no muestran ni exigen captura de números de
serie durante la recepción.

### 6.2 Captura durante la recepción

En el detalle de una orden autorizada:

1. Capturar la cantidad en **RECIBIR AHORA**.
2. Seleccionar **CAPTURAR NÚMEROS DE SERIE**.
3. Seleccionar el producto.
4. Capturar una serie por unidad.
5. Capturar la fecha de vencimiento de garantía.
6. Editar o eliminar datos si es necesario.
7. Pulsar **Aceptar**.
8. Confirmar con **RECIBIR MERCANCÍA**.

La validación exige que el número de series coincida con la cantidad recibida del
producto serializado.

### 6.3 Garantía

La garantía se maneja por número de serie y utiliza el calendario visual
`JDateChooser`.

Características:

- Fecha en formato `dd/MM/yyyy`.
- Fecha actual precargada para nuevos registros.
- Fecha existente precargada al editar.
- Registros antiguos sin fecha pueden completarse posteriormente.
- La fecha se almacena en `GARANTIA_VENCE`.

### 6.4 Unicidad de la serie

Un número de serie no puede repetirse:

- En la captura actual.
- En otro producto.
- En otra orden.
- En otra recepción.
- Al editar una serie existente.
- Al confirmar la recepción.

Si una serie ya existe, el sistema muestra un aviso y no permite continuar.

### 6.5 Almacenamiento

Archivo:

```text
data/BASES/REGISTRORECIBIR.xlsx
```

Hoja:

```text
SERIES_RECEPCION
```

Columnas:

| Columna | Campo | Descripción |
|---|---|---|
| A | `ID_RECEPCION` | Identificador de la recepción |
| B | `ORDENCOMPRA` | Orden relacionada |
| C | `CODIGO_PRODUCTO` | Código del producto |
| D | `NUMERO_SERIE` | Número de serie único |
| E | `FECHA_RECIBIDO` | Fecha de recepción |
| F | `USUARIO` | Usuario que registró |
| G | `NOMBRE_USUARIO` | Nombre del usuario |
| H | `GARANTIA_VENCE` | Fecha de vencimiento de garantía |

### 6.6 Consulta en inventarios

El botón **SERIES POR PRODUCTO** permite consultar:

- Código.
- Descripción.
- Número de serie.
- Orden de compra.
- Fecha de recepción.
- Vencimiento de garantía.

También permite buscar y editar una serie mediante doble clic.

---

## 7. Archivos de datos

Los archivos principales se localizan en `data/BASES/`:

| Archivo | Uso |
|---|---|
| `USUARIOS.xlsx` | Usuarios y autenticación |
| `PROVEEDORES.xlsx` | Catálogo de proveedores |
| `INVENTARIOS.xlsx` | Catálogo, existencias y configuración de series |
| `REGISTROC.xlsx` | Órdenes de compra |
| `INTORDENDECOMPRA.xlsx` | Detalle de productos por orden |
| `REGISTRORECIBIR.xlsx` | Recepciones y series |
| `MOVIMIENTOSINVENTARIO.xlsx` | Entradas y salidas manuales |
| `ACTIVIDADES.xlsx` | Actividad reciente del sistema |
| `REGISTROINCIDENCIAS.xlsx` | Incidencias de recepción |
| `REGISTRODEVOLUCIONES.xlsx` | Devoluciones |
| `PAGOS.xlsx` | Abonos y pagos |
| `TAREAS.xlsx` | Tareas y seguimiento |
| `CFDI.xlsx` | Catálogo CFDI |
| `FORMAPAGO.xlsx` | Catálogo de formas de pago |
| `METODOPAGO.xlsx` | Catálogo de métodos de pago |
| `TIPOMONEDA.xlsx` | Catálogo de monedas |
| `PRODUCTOPROVEEDORES.xlsx` | Relación de productos y proveedores |

Los archivos Excel son modificados durante la operación. Se recomienda cerrar la
aplicación y realizar copias de respaldo antes de hacer cambios manuales.

---

## 8. Presentación y experiencia de usuario

Se consolidaron estilos comunes en [EstiloAplicacion.java](./src/main/java/com/mycompany/ocxrst/util/EstiloAplicacion.java):

- Tipografía global.
- Botones.
- Campos de texto.
- Tablas.
- Calendarios.
- Colores corporativos.
- Bordes y fondos.
- Ventanas y diálogos.

También se corrigieron diálogos de captura para evitar fondos grises innecesarios y
mantener una apariencia blanca y consistente.

---

## 9. Validaciones y manejo de errores

El sistema valida:

- Campos obligatorios.
- Formatos de fechas.
- Cantidades positivas.
- Existencias disponibles.
- Productos serializados.
- Cantidad de series por unidades recibidas.
- Series repetidas.
- Duplicidad de RFC.
- Estados de órdenes.
- Archivos bloqueados por Excel.
- Archivos de datos inexistentes o vacíos.

Los errores de lectura y escritura se registran mediante `java.util.logging` y se
presentan al usuario con mensajes de operación.

---

## 10. Pruebas y verificaciones realizadas

Se verificaron los siguientes puntos durante la evolución reciente:

- Compilación Maven con Java 17.
- Resolución del error `ClassNotFoundException` al iniciar el login.
- Compilación de `PROVEEDORES.java` después de agregar series.
- Corrección de métodos duplicados.
- Corrección de diálogos personalizados.
- Corrección de fechas de garantía vacías.
- Validación de series repetidas.
- Validación de series existentes en `REGISTRORECIBIR.xlsx`.
- Pruebas existentes de entradas y salidas.
- Validaciones de componentes de inventario y PDF.

Pruebas automatizadas disponibles:

- [INICIARSESIONTest.java](./src/test/java/com/mycompany/ocxrst/INICIARSESIONTest.java)
- [ENTRADAINVENTARIOTest.java](./src/test/java/com/mycompany/ocxrst/ui/ENTRADAINVENTARIOTest.java)
- [SALIDAINVENTARIOTest.java](./src/test/java/com/mycompany/ocxrst/ui/SALIDAINVENTARIOTest.java)
- [ActividadEntradaInventarioTest.java](./src/test/java/com/mycompany/ocxrst/ui/ActividadEntradaInventarioTest.java)
- [PDFALTAProveedorTest.java](./src/test/java/com/mycompany/ocxrst/PDFALTAProveedorTest.java)
- [IconoVentanaUtilTest.java](./src/test/java/com/mycompany/ocxrst/IconoVentanaUtilTest.java)

---

## 11. Historial de trabajo reciente

### Control de series

- Se agregó el indicador `REQUIERE_SERIE` al inventario.
- Se agregó captura de series por producto durante la recepción.
- Se validó una serie por cada unidad recibida.
- Se añadió edición y eliminación de series.
- Se agregó consulta de series por producto.
- Se evitó la repetición global de números de serie.

### Garantías

- Se agregó `GARANTIA_VENCE`.
- Se agregó el calendario visual del proyecto.
- Se precarga la fecha actual para nuevas series.
- Se conservan las fechas existentes al editar.
- Se permite completar fechas faltantes de registros antiguos.

### Correcciones técnicas

- Se corrigieron errores de compilación parcial.
- Se corrigieron referencias inválidas de `JDialog`.
- Se corrigieron métodos duplicados.
- Se corrigieron llaves y ubicación de métodos en `PROVEEDORES.java`.
- Se corrigió el manejo de fechas vacías.
- Se verificó la compilación con Java 17.

### Mejoras de interfaz

- Se reemplazaron diálogos grises por diálogos personalizados.
- Se alinearon campos y botones con el estilo visual del sistema.
- Se agregaron columnas informativas a la consulta de series.
- Se mejoró el uso del calendario compartido.

---

## 12. Procedimiento operativo recomendado

### Registrar un producto serializado

1. Abrir **Inventarios**.
2. Seleccionar **Nuevo producto** o editar uno existente.
3. Capturar los datos del producto.
4. Activar **Requiere número de serie**.
5. Guardar.

### Recibir un producto serializado

1. Abrir una orden autorizada.
2. Abrir el detalle de la orden.
3. Capturar la cantidad en **RECIBIR AHORA**.
4. Abrir **CAPTURAR NÚMEROS DE SERIE**.
5. Seleccionar el producto.
6. Agregar una serie por unidad.
7. Confirmar la fecha de garantía de cada serie.
8. Pulsar **Aceptar**.
9. Pulsar **RECIBIR MERCANCÍA**.
10. Confirmar la recepción.

### Consultar una serie

1. Abrir **Inventarios**.
2. Pulsar **SERIES POR PRODUCTO**.
3. Buscar por código, serie, descripción u orden.
4. Consultar recepción y garantía.
5. Hacer doble clic para editar, si corresponde.

---

## 13. Recomendaciones de operación

- No editar manualmente las columnas de Excel mientras la aplicación está abierta.
- Cerrar `REGISTRORECIBIR.xlsx` antes de confirmar una recepción.
- Realizar respaldos periódicos de la carpeta `data/BASES`.
- Mantener actualizado Java 17 en el equipo de ejecución.
- Compilar antes de ejecutar después de modificar archivos Java.
- Verificar que la hoja `SERIES_RECEPCION` conserve sus encabezados.
- No reutilizar un número de serie que ya fue registrado.
- Capturar la garantía con el calendario para evitar errores de formato.

---

## 14. Pendientes y mejoras futuras

Los siguientes puntos no forman parte de la implementación descrita y pueden
considerarse para una siguiente etapa:

- Alertas visuales para garantías próximas a vencer.
- Filtros por garantía vencida, vigente o próxima a vencer.
- Exportación de reportes de garantías.
- Respaldo automático de archivos Excel.
- Migración de Excel a una base de datos transaccional.
- Limpieza de métodos antiguos no utilizados en `PROVEEDORES.java`.
- Pruebas automatizadas específicas para series y garantías.
- Control de permisos más granular por módulo.
- Auditoría detallada de cambios de series y fechas.

---

## 15. Estado de entrega

La funcionalidad descrita está integrada en el código fuente actual y la compilación
Maven con Java 17 fue validada durante los cambios recientes. El proyecto conserva
cambios locales de código, datos y archivos generados en `target`; antes de una
entrega formal se recomienda:

1. Ejecutar la suite completa de pruebas.
2. Revisar los archivos Excel modificados.
3. Eliminar o excluir artefactos generados de `target`.
4. Crear un respaldo de `data/BASES`.
5. Crear un commit con los cambios revisados.

