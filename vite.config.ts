import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import basicSsl from '@vitejs/plugin-basic-ssl'
import dns from 'node:dns'

// 解決某些電腦上 localhost 解析問題
dns.setDefaultResultOrder('verbatim')

export default defineConfig({
  plugins: [
    react(),
    basicSsl()
  ],
  server: {
    host: true,
    port: 5173,
    https: {} 
  }
})