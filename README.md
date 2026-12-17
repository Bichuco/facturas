# Facturas y pagos a cuenta

Web sencilla para ver el saldo pendiente de las facturas y apuntar pagos a cuenta. Usa una hoja de Google Sheets como base de datos, a través de un pequeño servidor de Apps Script que va dentro de la propia hoja.

En este repositorio no hay ningún dato ni ninguna clave. La dirección del servidor y la clave se escriben en la web y se guardan solo en el móvil o navegador donde se usa.

## Puesta en marcha (una sola vez)

### 1. Servidor en la hoja

1. Abre la hoja de Google Sheets.
2. Menú **Extensiones > Apps Script**.
3. Borra lo que haya en `Código.gs` y pega el contenido de [`Code.gs`](Code.gs). Guarda.
4. A la izquierda, **Configuración del proyecto** (rueda dentada) > **Propiedades del script** > **Añadir propiedad**:
   - Propiedad: `CLAVE`
   - Valor: una clave que te inventes (larga, que no uses en otro sitio).
5. Arriba a la derecha, **Implementar > Nueva implementación**:
   - Tipo: **Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
6. Pulsa **Implementar**, acepta los permisos que pide Google y copia la **URL de la aplicación web** (acaba en `/exec`).

"Cualquier usuario" hace falta para que la web pueda llamar al servidor, pero el servidor no da ningún dato ni guarda nada si no recibe la clave correcta.

### 2. Web

1. Abre la web (GitHub Pages de este repositorio).
2. Pega la URL de la aplicación web y la clave, y pulsa **Guardar y cargar**.
3. En el móvil, menú del navegador > **Añadir a pantalla de inicio**. Se abre como una app.

## Si cambias el código del servidor

En Apps Script: **Implementar > Gestionar implementaciones > Editar (lápiz) > Versión: Nueva versión > Implementar**. Así la URL no cambia.

## Cómo reparte los pagos la hoja

- Cada pago puede ir a hasta tres facturas. Se pagan primero esas, de la más antigua a la más nueva.
- Lo que sobra, o un pago sin factura elegida, va a la factura pendiente más antigua.
- Las facturas marcadas como "Pagada antes" no reciben pagos.
