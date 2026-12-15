# Asistente Contable en Telegram

Bot de Telegram en Python que registra y actualiza movimientos contables en un archivo Excel a partir de tickets o mensajes de texto con apoyo de inteligencia artificial (`google-genai`), manteniendo persistencia en un volumen (`/data`) y controles administrativos para gestionar plantillas y eliminar tickets.

## Funciones principales
- **Registro de tickets y movimientos:** Procesa tickets o notas en la hoja `Movimientos` respetando encabezados y estructura del libro.
- **Actualización por texto:** Permite actualizar campos como estado o ingreso en caja indicando el número o ID del ticket.
- **Descarga del Excel:** Envía el archivo contable activo desde Telegram mediante `/excel`.
- **Gestión de ruta y plantilla (Admin):** Cambia o consulta la ruta activa del Excel (`/ruta`) y reemplaza la plantilla con respaldo automático (`/reiniciar_excel confirmar`).
- **Eliminación segura de tickets (Admin):** Flujo en dos pasos con confirmación (`Eliminar` / `Cancelar`) mediante `/eliminar_ticket`, ajustando filas y rangos de tabla sin tocar los encabezados.

## Requisitos previos
- Repositorio en GitHub con el código del proyecto y la plantilla Excel base.
- Bot creado en Telegram mediante `@BotFather` y su token.
- Clave de API de Gemini (`GEMINI_API_KEY`).
- Proyecto en Railway con un servicio *worker* y un **volumen persistente montado en `/data`**.

## Variables de entorno
Configura estas variables en tu servicio de Railway (pestaña **Variables**):

| Variable | Descripción | Ejemplo |
| :--- | :--- | :--- |
| `TELEGRAM_TOKEN` | Token del bot generado en `@BotFather`. | `123456789:AAExampleToken` |
| `GEMINI_API_KEY` | Clave de API para procesar tickets y texto. | `AIza...` |
| `ADMIN_ID` | ID numérico de Telegram con permisos de administración. | `987654321` |

> Nota: Si agregas variables adicionales para rutas, nombres de archivo o usuarios permitidos, documéntalas aquí y configúralas también en Railway.

## Instalación y despliegue en Railway
1. Sube el código y la plantilla Excel a la rama `main` de tu repositorio en GitHub.
2. Crea o abre el proyecto en Railway y despliega el servicio *worker* conectado al repositorio.
3. Crea y monta un **volumen persistente** en la ruta `/data`.
4. Agrega las variables de entorno necesarias en la pestaña **Variables** y espera a que el despliegue quede activo.
5. Desde la cuenta configurada en `ADMIN_ID`, verifica la ruta con `/ruta` y aplica la plantilla inicial si corresponde con `/reiniciar_excel confirmar`.

## Estructura del Excel
- El sistema trabaja sobre la ruta activa (por defecto `/data/Contabilidad.xlsx`) y protege la fila de encabezados al buscar, actualizar o borrar registros.
- Mantén la hoja `Movimientos` y las hojas de resumen o control (como `Día`, `Semana` o `Mes`) con la estructura esperada por la plantilla.

## Comandos principales
- `/excel` *(cualquier usuario, solo lectura)*: Descarga el archivo Excel activo.
- `/ruta` *(solo `ADMIN_ID`)*: Muestra la ruta activa o permite cambiarla (`/ruta /data/OtroArchivo.xlsx`).
- `/reiniciar_excel confirmar` *(solo `ADMIN_ID`)*: Crea un respaldo del archivo actual en `/data` y restablece/aplica la plantilla.
- `/eliminar_ticket` *(solo `ADMIN_ID`)*: Busca un ticket por ID, muestra sus datos y pide confirmación antes de borrar la fila y ajustar la tabla.

## Mantenimiento y buenas prácticas
- **Antes de cambiar plantilla:** Sube la plantilla actualizada a `main`, espera el despliegue en Railway y ejecuta `/reiniciar_excel confirmar` para conservar respaldo del archivo anterior.
- **Antes de borrar tickets:** Confirma bien el ID y revisa los datos mostrados en el paso previo antes de pulsar **Eliminar**.
- **Cambios de permisos:** Si cambias `ADMIN_ID` en Railway, espera a que termine el redespliegue automático antes de probar los comandos administrativos.