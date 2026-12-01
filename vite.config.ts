import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { fileURLToPath } from 'node:url'

// https://vite.dev/config/
export default defineConfig(({ mode }) => {
  const isChromeBuild = mode === 'chrome'

  return {
    base: './',
    define: {
      // 界面上显示的版本号（北京时间的发布时间），方便确认飞书里打开的是不是最新版。
      'import.meta.env.VITE_BUILD_LABEL': JSON.stringify(
        new Date().toLocaleString('zh-CN', {
          timeZone: 'Asia/Shanghai',
          month: '2-digit',
          day: '2-digit',
          hour: '2-digit',
          minute: '2-digit',
          hour12: false,
        }),
      ),
    },
    publicDir: isChromeBuild ? 'chrome' : 'public',
    plugins: [react()],
    resolve: {
      alias: {
        '@runtime-host': fileURLToPath(
          new URL(isChromeBuild ? './src/chromeHost.ts' : './src/feishu.ts', import.meta.url),
        ),
      },
    },
    server: {
      allowedHosts: true,
    },
  }
})
