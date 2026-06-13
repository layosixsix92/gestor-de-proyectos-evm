import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
    plugins: [react()],
    base: '/gestor-de-proyectos-evm/',
    build: {
        outDir: 'dist',
        assetsDir: 'assets'
    }
});