import { ismouPage } from '@ismou-workspace/ui/vite';
import { phosphorIcons } from '@ismou-workspace/ui/vite/phosphor-icons';
import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

/** The Office API in development; in production it serves this client itself. */
const OFFICE_API_URL = 'http://localhost:4500';

export default defineConfig({
  plugins: [react(), tailwindcss(), ismouPage('office'), phosphorIcons()],
  server: {
    port: 5178,
    strictPort: true,
    proxy: {
      '/api': OFFICE_API_URL,
      '/.well-known': OFFICE_API_URL,
      '/icons': OFFICE_API_URL,
      '/templates': OFFICE_API_URL,
    },
  },
});
