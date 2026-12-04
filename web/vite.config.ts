import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
export default defineConfig({
  plugins:[react()],
  server:{
    port:5603,
    proxy:{'/api':{target:'http://127.0.0.1:5602',changeOrigin:false}}
  }
})
