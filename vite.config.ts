import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { createArticleMetadataMiddleware } from './server/article-metadata.mjs'

export default defineConfig({
  plugins: [
    react(),
    {
      name: 'article-metadata-api',
      configureServer(server) {
        server.middlewares.use(createArticleMetadataMiddleware())
      },
    },
  ],
})
