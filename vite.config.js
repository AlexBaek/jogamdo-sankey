import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// GitHub Pages: repo 이름에 맞게 base를 수정하세요
// 예: https://username.github.io/jogamdo-sankey/ → base: '/jogamdo-sankey/'
// 커스텀 도메인 사용 시: base: '/'
export default defineConfig({
  plugins: [react()],
  base: '/jogamdo-sankey/',
})
