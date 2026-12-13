import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  // './' = działa pod dowolnym adresem, także https://login.github.io/nazwa-repo/
  base: './',
  clearScreen: false,
  server: { port: 1420, strictPort: true },
});
