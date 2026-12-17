import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// 宿主 iframe 用「目录地址」加载插件，资源必须是相对路径 → base 必须是 './'
export default defineConfig({
  base: './',
  plugins: [react()],
  server: {
    host: '127.0.0.1',
    port: 5173,
    strictPort: true,
  },
  build: {
    outDir: 'dist',
    sourcemap: false,
  },
})
