# pfSense Hardware Migration Studio (`pfsense-config-migrator`)

Herramienta gráfica de escritorio en **PowerShell (Windows Forms)** diseñada para migrar configuraciones (`config.xml`) de **pfSense** entre appliances con distinto hardware de red, evitando errores de asignación de interfaces, paquetes residuales o reglas huérfanas.

## ✨ Características principales

* **Interfaz Gráfica + Asistente Guiado (Wizard de 5 pasos):** Permite realizar toda la migración de forma asistida o revisar cada detalle manualmente en pestañas separadas.
* **Mapeo Inteligente de Tarjetas y Túneles:** Detecta automáticamente el rol de cada interfaz antigua (`WAN`, `LAN`, `OPTx`, `VLANs`, `PPPoE`, `OpenVPN`, `WireGuard`) y sugiere su equivalente en el nuevo hardware mediante desplegables.
* **Fusión de Interfaces Troncales:** Si consolidas varias interfaces físicas antiguas en una sola tarjeta nueva (o VLANs), detecta el conflicto y ofrece **fusionar automáticamente** las reglas de firewall, NAT, DHCP y servicios asociados hacia la interfaz destino.
* **Detección de Paquetes Residuales / Huérfanos:** Identifica secciones XML pertenecientes a paquetes que fueron desinstalados (Suricata, pfBlockerNG, Squid, WireGuard, etc.) y recomienda excluirlos para mantener un XML limpio.
* **Comparador y Editor Diff XML en vivo:** Permite inspeccionar sección por sección las diferencias entre el equipo antiguo y el nuevo, elegir qué conservar y editar el XML resultante con validación de sintaxis en tiempo real.
* **Validación de Integridad de Red:** Comprueba interfaces duplicadas, VLANs sin interfaz padre activa y dependencias PPPoE antes de exportar el archivo final.

## 📂 Arquitectura del proyecto

| Archivo | Rol | Descripción |
| :--- | :--- | :--- |
| **`pfSense-GUI.ps1`** | **Punto de entrada** | Interfaz gráfica principal (Windows Forms), pestañas de revisión de red, comparador Diff XML y validación previa a la exportación. |
| **`pfSense-Wizard.ps1`** | Módulo de apoyo | Asistente paso a paso (5 pasos) con detección de conflictos y fusión guiada de interfaces lógicas. |
| **`pfSense-Core.ps1`** | Motor XML | Lógica de análisis de nodos XML, evaluación de dependencias, detección de paquetes huérfanos, fusión de referencias y exportación final. |

## 🛠️ Requisitos

* **Sistema Operativo:** Windows 10 / Windows 11 o Windows Server (con entorno gráfico).
* **PowerShell:** Windows PowerShell 5.1 o PowerShell 7+ (con soporte para `.NET Windows.Forms` y `System.Drawing`).
* Sin dependencias externas ni instalación requerida.

## 🚀 Cómo ejecutarlo

1. **Clona o descarga el repositorio** manteniendo los tres archivos `.ps1` en la misma carpeta:
   ```powershell
   git clone [https://github.com/ChejovSuzdal/pfsense-config-migrator.git
   cd pfsense-config-migrator
   ```

2. **Ejecuta la aplicación principal (`pfSense-GUI.ps1`):**
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\pfSense-GUI.ps1
   ```
   *(También puedes hacer clic derecho sobre `pfSense-GUI.ps1` -> **Ejecutar con PowerShell**).*

3. **Flujo de trabajo recomendado:**
   1. Exporta el `config.xml` de tu pfSense antiguo y el `config.xml` base (recién instalado) de tu nuevo hardware.
   2. Pulsa **1. Cargar XML Antiguo** y **2. Cargar XML Nuevo**.
   3. Haz clic en **Asistente Paso a Paso (Wizard)** para mapear tarjetas físicas, fusionar interfaces si procede y filtrar secciones.
   4. Revisa el resultado en las pestañas **Revisión 1 (Interfaces/VLANs)** y **Revisión 2 (Secciones y Comparador XML)**.
   5. Pulsa **3. Validar y Exportar XML Migrado...** y restaura el fichero resultante en el nuevo appliance desde *Diagnostics > Backup & Restore*.

## ⚠️ Seguridad y Advertencias
* **Copia de seguridad previa:** Realiza siempre un backup completo de ambos firewalls antes de aplicar cambios.
* **Datos sensibles:** Nunca subas tus archivos `config.xml` reales a repositorios públicos (contienen hashes de contraseñas, claves privadas de VPN/Certificados y reglas internas).

## 📄 Licencia y Uso Comercial
Distribuido bajo un modelo de **Licencia Dual** (ver archivo [LICENSE](LICENSE)):

* **Uso Comunitario / No Comercial (`CC BY-NC-SA 4.0`):** Gratuito para uso personal, educativo o interno sin ánimo de lucro. Cualquier modificación o redistribución debe reconocer la autoría original (*"Basado en el trabajo de ChejovSuzdal - agr.suzdal@gmail.com"*) e indicar los cambios realizados.
* **Uso Comercial:** Si deseas utilizar esta herramienta con fines comerciales, integrarla en productos de pago o emplearla en servicios gestionados (MSP) o consultoría a terceros, contacta con el autor en **[agr.suzdal@gmail.com]** para acordar una licencia comercial.
