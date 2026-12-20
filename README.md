<p align="center">
  <img src="logoOptica.png" alt="Óptica AAXIS - MM OptiFlow" width="160" />
</p>

<h1 align="center">Óptica AAXIS — MM OptiFlow</h1>

<p align="center">
  <strong>Sistema Integrado de Gestión de Ventas, Base de Datos Relacional y Business Intelligence</strong><br />
  Excel + VBA · Microsoft Access (SQL) · Power BI · Automatización Word / PDF / Outlook
</p>

---

## Descripción general

**Óptica AAXIS (MM OptiFlow)** es un proyecto integrador que digitaliza y automatiza el ciclo comercial completo de una óptica: registro de clientes, catálogo de productos, captura de ventas con folios automáticos, almacenamiento relacional en Microsoft Access, generación de comprobantes en PDF, envío por correo con Microsoft Outlook, informes ejecutivos en Word y análisis visual en vivo con Power BI.

> **Nota sobre los datos:** Todos los registros en la base de datos y los comprobantes incluidos en `Comprobantes_PDF/` corresponden a **datos ficticios de prueba** generados únicamente para fines académicos y demostrativos.

---

## Arquitectura y flujo del sistema

```text
Excel + VBA (Sistema_De_Ventas_OpticaAAXIS.xlsm)
  ├── UserForms de captura y consulta
  ├── Generación de comprobantes PDF (Comprobantes_PDF/)
  ├── Envío automatizado por Outlook (adjunto PDF)
  ├── Informes ejecutivos en Word (Reportes_Word/)
  └── Sincronización con Access (OpticaAAXIS.accdb)
            │
            ▼
Power BI Desktop (Dashboard_OpticaAAXIS.pbix)
  └── KPIs y gráficos conectados a DetalleVentas
```

---

## Contenido del repositorio

| Archivo / Carpeta | Descripción |
| :--- | :--- |
| `Sistema_De_Ventas_OpticaAAXIS.xlsm` | Aplicación principal en Excel con macros y formularios VBA |
| `OpticaAAXIS.accdb` | Base de datos relacional en Microsoft Access (tablas y 6 consultas SQL) |
| `Dashboard_OpticaAAXIS.pbix` | Tablero interactivo de Power BI conectado al modelo de ventas |
| `Informe Tecnico Optica AAXIS.pdf` | Documentación técnica completa, arquitectura, diagramas y capturas |
| `Manual de Usuario Optica AAXIS.pdf` | Guía paso a paso para operar el sistema |
| `Comprobantes_PDF/` | Ejemplos de comprobantes generados automáticamente (`AAX-0038`–`AAX-0047`) |
| `Reportes_Word/` | Informe de resultados generado automáticamente en `.docx` |
| `logoOptica.png` | Identidad visual utilizada en los formularios, comprobantes y reportes |

---

## Componentes técnicos principales

El libro de Excel y la base de datos integran **1,862 líneas de código real** (VBA + SQL):

- **4 Formularios (`UserForm` VBA):**
  - `frmRegistroVenta` — Captura de ventas, cálculo de subtotales/totales, método de pago y folio consecutivo.
  - `frmNuevoCliente` — Alta y validación de clientes.
  - `frmNuevoProducto` — Alta de productos en catálogo.
  - `frmConsultaAccess` — Consulta directa de registros almacenados en Access.
- **5 Módulos estándar VBA:**
  - `ModPrincipal_Ventas` — Lógica central de negocio, validaciones y control de folios.
  - `ModAccess_Conexion` — Conexión y sincronización con `OpticaAAXIS.accdb`.
  - `ModComprobante_Outlook` — Exportación de comprobantes a PDF y preparación de correo en Microsoft Outlook.
  - `ModTablasDinamicas` — Actualización automatizada de tablas y gráficos dinámicos.
  - `ModWord_Informe` — Generación de reportes ejecutivos en Microsoft Word.
- **Eventos en 7 hojas** (`Hoja1`–`Hoja7`) y **6 consultas SQL** almacenadas en Access.

---

## Indicadores y visualización en Power BI

El tablero `Dashboard_OpticaAAXIS.pbix` se conecta a la tabla `DetalleVentas` de `OpticaAAXIS.accdb` para mostrar métricas actualizables en un clic:

- **4 Tarjetas KPI:** Ventas Totales, Número de Operaciones, Ticket Promedio por Venta y Unidades Ópticas Vendidas.
- **4 Gráficos interactivos:** Ventas por Periodo, Ingresos por Categoría, Top Productos y Clientes con Mayor Volumen.
- **Dataset de demostración:** 46 operaciones registradas ($60.77 mil en ventas totales, $1.32 mil de ticket promedio y 58 unidades vendidas).

---

## Cómo ejecutarlo localmente

### Requisitos
- **Windows** con Microsoft Excel, Microsoft Access y (opcional para envío de correos) Microsoft Outlook.
- **Power BI Desktop** (para abrir y actualizar `Dashboard_OpticaAAXIS.pbix`).
- Habilitar macros al abrir `Sistema_De_Ventas_OpticaAAXIS.xlsm`.

### Pasos
1. Clona o descarga este repositorio en una carpeta local sin espacios problemáticos si deseas probar las rutas de conexión.
2. Mantén `Sistema_De_Ventas_OpticaAAXIS.xlsm` y `OpticaAAXIS.accdb` en la **misma carpeta**.
3. Abre `Sistema_De_Ventas_OpticaAAXIS.xlsm`, habilita las macros y navega desde la hoja `Inicio`.
4. Para explorar los resultados sin instalar Office, consulta directamente `Informe Tecnico Optica AAXIS.pdf`, `Manual de Usuario Optica AAXIS.pdf` y los ejemplos en `Comprobantes_PDF/`.

---

## Autor

**Manuel Minutti Moreno** — Ingeniería en Tecnologías de la Información y Comunicaciones (ITP)  
GitHub: [@minutti2109](https://github.com/minutti2109)
