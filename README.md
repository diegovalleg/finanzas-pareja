# Finanzas en pareja

App web para que Diego y Ali vean juntos sus gastos: la cuenta mancomunada de la casa (aportes y gastos por categoría) y los gastos personales de cada uno. Todo es visible para los dos.

- `index.html`: la app completa (un solo archivo, sin instalar nada).
- `Codigo.gs`: el script de Google que guarda los datos en su hoja de **Google Sheets**.

Cada gasto o aporte es una fila en la pestaña **Movimientos** de la hoja, y los ingresos y presupuestos están en la pestaña **Ajustes**. Pueden abrir la hoja cuando quieran para ver, filtrar o hacer gráficos.

## Cómo conectarla a Google Sheets (unos 10 minutos)

### 1. Crear la hoja y el script
1. Crea una hoja nueva en https://sheets.new (por ejemplo, "Finanzas en pareja").
2. En la hoja, abre **Extensiones > Apps Script**.
3. Borra lo que aparece, pega todo el contenido de `Codigo.gs` y cambia `CAMBIA-ESTA-CLAVE` por una clave que solo ustedes dos sepan.
4. Guarda (ícono de disquete).

### 2. Publicar el script
1. Arriba a la derecha: **Implementar > Nueva implementación**.
2. En el engranaje elige **Aplicación web**.
3. **Ejecutar como:** Yo. **Quién tiene acceso:** Cualquier persona.
4. Presiona **Implementar** y autoriza con tu cuenta de Google. Si sale "Google no verificó esta app", entra en **Configuración avanzada > Ir a … (no seguro)**: es tu propio script.
5. Copia la **URL de la aplicación web** (termina en `/exec`).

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

### Si cambias el script
Después de editar `Codigo.gs` en Apps Script, ve a **Implementar > Administrar implementaciones > editar (lápiz) > Versión: Nueva versión > Implementar**. Así la URL sigue siendo la misma.

## Cómo se sincroniza
Lo que registra uno se guarda en la hoja al momento. El otro lo ve al abrir la app o, si ya la tiene abierta, en menos de un minuto.
