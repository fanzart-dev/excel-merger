import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// Served from https://fanzart-dev.github.io/excel-merger/, so assets need the
// repo name as a base path. `npm run dev` stays at the root.
export default defineConfig(({ command }) => ({
  plugins: [react()],
  base: command === 'build' ? '/excel-merger/' : '/',
  server: { port: 5174 },
}));
