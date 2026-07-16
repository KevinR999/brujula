# Brújula

Simulador de precios, rentabilidad y adquisición de clientes (CAC/LTV) para negocios.

## Requisitos

- [Node.js](https://nodejs.org) 18 o superior (incluye `npm`).

## Cómo correrlo

1. Abre una terminal en esta carpeta.
2. Instala las dependencias:

   ```bash
   npm install
   ```

3. Inicia el servidor de desarrollo:

   ```bash
   npm run dev
   ```

4. Abre en tu navegador la URL que te muestre la terminal (normalmente `http://localhost:5173`).

## Cómo generar una versión para producción

```bash
npm run build
```

Esto crea una carpeta `dist/` con los archivos estáticos listos para subir a cualquier hosting
(Vercel, Netlify, GitHub Pages, un servidor propio, etc.).

## Estructura del proyecto

```
brujula/
├── index.html          punto de entrada HTML
├── package.json        dependencias y scripts
├── vite.config.js       configuración de Vite
└── src/
    ├── main.jsx         monta la app de React
    ├── index.css        estilos base (fondo, reset)
    └── App.jsx          toda la lógica y la interfaz del simulador
```

## Notas

- Los datos se guardan automáticamente en el `localStorage` del navegador — son locales a
  cada navegador/dispositivo, no se sincronizan entre computadores ni se envían a ningún servidor.
- El botón "Excel" exporta el comparativo de escenarios y el detalle de canales a un archivo `.xlsx`.
- El selector de moneda solo cambia el formato de los números — no hace conversión real
  entre monedas.

## Ideas para seguir extendiendo

- Soporte multi-producto (varios productos/servicios en el mismo negocio).
- Conversión de divisas con tasas de cambio en vivo.
- Autenticación + guardado en la nube para acceder desde varios dispositivos.
