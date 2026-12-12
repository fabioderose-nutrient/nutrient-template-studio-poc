import path from 'node:path';
import { defineConfig, loadEnv, type Plugin } from 'vite';
import { createApi } from './server/api';

function templateApi(env: Record<string, string | undefined>): Plugin {
  const api = createApi({
    env,
    dataDir: path.resolve(env.DATA_DIR ?? 'data'),
    seedDir: path.resolve('templates'),
  });
  return {
    name: 'template-api',
    configureServer: (server) => {
      server.middlewares.use(api);
    },
    configurePreviewServer: (server) => {
      server.middlewares.use(api);
    },
  };
}

export default defineConfig(({ mode }) => {
  // Server-only variables: they stay in Node and are never bundled into the browser code.
  const env = { ...loadEnv(mode, process.cwd(), ''), ...process.env };
  return {
    plugins: [templateApi(env)],
    server: { port: 5173 },
    build: { chunkSizeWarningLimit: 8192 },
  };
});
