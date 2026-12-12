# Finanzas en pareja

App web para que Diego y Ali vean juntos sus gastos: la cuenta mancomunada de la casa (aportes y gastos por categoría) y los gastos personales de cada uno. Todo es visible para los dos.

Es un solo archivo, `index.html`, sin instalación ni compilación. Los datos se guardan en **Supabase** (base de datos gratuita) y solo pueden entrar los dos correos autorizados.

## Cómo ponerla en línea

### 1. Crear la base de datos (Supabase, gratis)
1. Entra a https://supabase.com, crea una cuenta y un proyecto nuevo (región: São Paulo es la más cercana a Perú).
2. Abre **SQL Editor > New query**, pega el contenido de `supabase.sql`, cambia los dos correos por los de ustedes y presiona **Run**.
3. Ve a **Project Settings > API** y copia la **Project URL** y la clave **anon public**.

### 2. Conectar la app
En `index.html`, busca estas dos líneas y pega los valores:

```js
const SUPABASE_URL = 'https://xxxx.supabase.co';
const SUPABASE_ANON_KEY = 'eyJ...';
```

La clave *anon* está hecha para ir en páginas web: no da acceso a nada por sí sola, porque las reglas de `supabase.sql` solo dejan leer y escribir a los dos correos autorizados.

### 3. Publicar la web
- **Vercel o Netlify (recomendado, gratis con repositorio privado):** crea una cuenta con GitHub, elige *Add new project*, selecciona este repositorio y publica. No hace falta configurar nada más.
- **GitHub Pages:** solo es gratis si el repositorio es público. Settings > Pages > Deploy from branch `main`.

### 4. Permitir el inicio de sesión
En Supabase, **Authentication > URL Configuration**, pon la dirección de la web publicada en **Site URL** (y en *Redirect URLs*). Así funciona el enlace que llega por correo para entrar.

Cuando ambos hayan entrado una vez, puedes desactivar nuevos registros en **Authentication > Sign In / Providers > Allow new users to sign up**.

## Cómo ver la base de datos
En Supabase, **Table Editor > movs**: cada fila es un gasto o aporte (columna `data`). Los ajustes (ingresos y presupuesto) están en la tabla `config`. Desde ahí también se puede exportar a CSV.
