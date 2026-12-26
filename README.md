# Finanzas en pareja

App web para que Diego y Ali vean juntos sus gastos: la cuenta mancomunada de la casa (aportes y gastos por categoría) y los gastos personales de cada uno. Todo es visible para los dos.

- `index.html`: la app completa (un solo archivo, sin instalar nada).
- `Codigo.gs`: el script de Google que guarda los datos en su hoja de **Google Sheets**.
- `manifest.webmanifest`, `sw.js` e íconos: permiten instalarla en el celular y abrirla sin internet.

Cada gasto o aporte es una fila en la pestaña **Movimientos** de la hoja, y los ingresos y presupuestos están en la pestaña **Ajustes**. Pueden abrir la hoja cuando quieran para ver, filtrar o hacer gráficos.

## Cómo conectarla a Google Sheets (unos 10 minutos)

### 1. Crear la hoja y el script
1. Crea una hoja nueva en https://sheets.new (por ejemplo, "Finanzas en pareja").
2. En la hoja, abre **Extensiones > Apps Script**.
3. Borra lo que aparece, pega todo el contenido de `Codigo.gs` y cambia `CAMBIA-ESTA-CLAVE` por una clave que solo ustedes dos sepan (mejor larga, por ejemplo una frase de 4 o 5 palabras). Mientras no la cambies, el script no guarda nada.
4. Guarda (ícono de disquete).

### 2. Publicar el script
1. Arriba a la derecha: **Implementar > Nueva implementación**.
2. En el engranaje elige **Aplicación web**.
3. **Ejecutar como:** Yo. **Quién tiene acceso:** Cualquier persona.
4. Presiona **Implementar** y autoriza con tu cuenta de Google. Si sale "Google no verificó esta app", entra en **Configuración avanzada > Ir a … (no seguro)**: es tu propio script.
5. Copia la **URL de la aplicación web** (termina en `/exec`). Si la abres en el navegador debe decir "el script está funcionando".

"Cualquier persona" solo significa que la app puede hablar con el script: sin la clave, el script no muestra ni guarda nada.

### 3. Conectar la app
En `index.html`, pega esa URL en esta línea:

```js
const SHEETS_URL = 'https://script.google.com/macros/s/.../exec';
```

La clave **no** va en el código. La primera vez que cada uno abra la app, se la pedirá y quedará guardada en ese celular o computadora.

### 4. Publicar la web
- **GitHub Pages (gratis si el repositorio es público):** Settings > Pages > Deploy from a branch > `main` / `root`. La web queda en `https://diegovalleg.github.io/finanzas-pareja/`. Hacer público el repositorio es seguro: el código no tiene la clave ni datos.
- **Vercel o Netlify (gratis con repositorio privado):** entra con tu cuenta de GitHub, *Add new project*, elige este repositorio y publica.

### 5. Instalarla en el celular
- **iPhone (Safari):** abre la web, toca **Compartir > Agregar a inicio**.
- **Android (Chrome):** abre la web, menú **⋮ > Instalar app** (o "Agregar a la pantalla principal").

Queda como una app más, con su ícono, y abre aunque no haya internet.

### Si cambias el script
Después de editar `Codigo.gs` en Apps Script, ve a **Implementar > Administrar implementaciones > editar (lápiz) > Versión: Nueva versión > Implementar**. Así la URL sigue siendo la misma.

### Si cambias index.html
En `sw.js` sube el número de `VERSION` (por ejemplo `fp-v2` → `fp-v3`) para que los celulares descarguen la versión nueva.

## Pagos fijos
En **Casa** (y en la pestaña de cada uno) está la tarjeta **Pagos fijos**: alquiler, luz, agua, internet, mantenimiento, comida, o lo que quieran.
- Cada uno tiene monto estimado y **fecha límite**: un día del mes (1 al 30) o **Fin de mes** (ej. el alquiler). La app muestra "Pagar hasta el …", cuántos días faltan, si está vencido o cuándo se pagó.
- **Frecuencia:** cada mes, cada 2, 3 o 6 meses, o cada año (ej. shampoo o toallas higiénicas cada 2 meses). Solo aparece y avisa en los meses que toca; los demás meses se ve en "Otros meses".
- La fecha se elige en un **calendario**. Si un mes se paga en otra fecha, toca el recuadro de la fecha y cámbiala **solo para ese mes** (o vuelve a la normal).
- **Pagar** abre el formulario ya lleno; si el monto cambió (la luz, por ejemplo) se ajusta ahí. Queda como gasto del mes.
- En **Resumen** aparece solo lo que falta pagar del mes.
- Se guardan en la pestaña **Pagos fijos** de la hoja.

## Notificación en el iPhone el día del pago
Las manda la misma app (Web Push), sin otras apps.
1. En el iPhone, abre la app desde el ícono de tu inicio (Safari › Compartir › Agregar a inicio). Requiere iOS 16.4 o más nuevo.
2. En la app: **Ajustes › Avisos de pagos › Activar notificaciones** y acepta. Cada uno en su celular.
3. Toca **Enviar prueba** para comprobarlo.
4. En Apps Script ejecuta **activarAvisos** una vez: desde ahí, todos los días a las 8 a. m. avisa los pagos que vencen en los próximos 3 días y los que vencen hoy (casa a los dos, personales al dueño).

El script crea solo sus claves de seguridad (VAPID) y las guarda en las propiedades del proyecto.

## Avisos por correo (opcional)
El script revisa todos los días (8 a. m.) qué pagos fijos vencen y manda un correo: los de la casa a los dos, los personales solo al dueño. Si ya se registró el pago, no avisa. Con la app de Gmail llega como notificación al celular.

1. En `Codigo.gs` llena `CORREOS` (y si quieres cambia `HORA_AVISO` o `AVISAR_DIAS_ANTES`).
2. En Apps Script › **Configuración del proyecto**, revisa que la zona horaria sea **(GMT-05:00) Lima**.
3. Arriba elige la función **activarAvisos** y pulsa **Ejecutar** (una sola vez). Acepta los permisos.
4. Para probar ya: elige **probarAviso** y pulsa **Ejecutar**. Para apagarlos: **desactivarAvisos**.

## Cómo se sincroniza
- Lo que registra uno se sube a la hoja al momento. El otro lo ve al abrir la app o, si ya la tiene abierta, en menos de un minuto.
- **Sin internet:** la app abre con la última copia y los cambios quedan en espera en ese dispositivo (arriba dice "Sin conexión · N cambios por subir"). Cuando vuelve la conexión se suben solos, en orden. No se pierden aunque cierres la app.
- La clave viaja siempre dentro del mensaje (POST), nunca en la URL.
- Si alguien edita la hoja a mano, los montos se leen bien con punto o con coma (`12.50`, `12,50`, `S/ 1,250.50`).
- Los ingresos y presupuestos se ponen en **Ajustes** dentro de la app; el código no trae montos reales.
