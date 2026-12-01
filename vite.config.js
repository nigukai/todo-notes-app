import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  base: './',
  plugins: [react()],
  server: {
    watch: {
      // 不监听打包产物与归档目录：里面的 68MB exe 被占用时会抛 EBUSY，
      // 把 dev server 的 watcher 直接打挂（2026-11-23 发生过一次）。
      ignored: [
        '**/release/**',
        '**/历史版本/**',
        '**/dist/**',
        '**/*.exe',
        '**/*.asar',
        '**/预览截图/**'
      ]
    }
  }
})
