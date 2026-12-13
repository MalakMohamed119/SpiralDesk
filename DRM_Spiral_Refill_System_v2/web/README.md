# DRM Spiral Refill — Angular Web App

The web version is built with Angular and can be hosted as a static site on Vercel. Excel and CSV files are read locally in the browser and are not uploaded to a server.

## Run locally

```sh
npm install
npm start
```

## Build

```sh
npm run build
```

The deployable browser files are written to `web-dist/browser`. The Vercel configuration uses the `web` folder as the project root.

The app has an Arabic/English language toggle, preserves the refill calculations, displays per-spiral unit prices separately from sold quantity, shows refund quantities in red, reports spirals without sales, and exports an Excel report.
