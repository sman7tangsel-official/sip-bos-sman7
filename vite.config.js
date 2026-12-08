import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

export default defineConfig({
  base: '/sip-bos-sman7/',
  plugins: [react(), tailwindcss()],
})