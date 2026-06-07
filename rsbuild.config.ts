import { defineConfig } from '@rsbuild/core';
import { pluginReact } from '@rsbuild/plugin-react';

// Docs: https://rsbuild.rs/config/
export default defineConfig({
  plugins: [pluginReact()],
  server: {
    setup: ({ server }) => {
      server.middlewares.use((req, res, next) => {
        if (req.url && (req.url.startsWith('/x2t-1/') || req.url.startsWith('/x2t/'))) {
          res.setHeader('Content-Encoding', 'br');
          if (req.url.endsWith('.js')) {
            res.setHeader('Content-Type', 'application/javascript; charset=utf-8');
          } else if (req.url.endsWith('.wasm')) {
            res.setHeader('Content-Type', 'application/wasm');
          }
        }
        next();
      });
    },
  },
});
