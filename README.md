# Mi App Fitness

Prototipo exportado desde Claude, listo para desplegar en Vercel.

## Probarlo en tu computadora (opcional)

```bash
npm install
npm run dev
```

Abrí http://localhost:5173

## Desplegar en Vercel

1. Subí esta carpeta a un repositorio de GitHub:
   ```bash
   git init
   git add .
   git commit -m "primera version"
   git branch -M main
   git remote add origin <URL_DE_TU_REPO>
   git push -u origin main
   ```
2. En vercel.com, "Add New Project" → elegí el repositorio.
3. Vercel detecta Vite automáticamente. Tocá "Deploy".
4. En 1-2 minutos tenés una URL pública tipo `tu-proyecto.vercel.app`.

## Limitaciones de esta versión (a resolver en el próximo paso)

- **Los datos viven en el navegador de cada persona** (localStorage), no en una base de datos. Si el usuario borra el caché o cambia de dispositivo, pierde sus datos.
- **No hay login ni cobro real de la suscripción** — la pantalla de "Cuenta" es una simulación visual.
- **No hay notificaciones push reales** — el aviso de "todavía no entrenaste hoy" solo aparece dentro de la app mientras la tenés abierta.

El paso siguiente natural es conectar Supabase (base de datos + autenticación), lo que resuelve estos puntos a la vez.
