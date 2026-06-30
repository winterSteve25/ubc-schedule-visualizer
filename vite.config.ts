import { defineConfig } from 'vite'
import react, { reactCompilerPreset } from '@vitejs/plugin-react'
import babel from '@rolldown/plugin-babel'

// https://vite.dev/config/
export default defineConfig({
  // Project page is served from https://<user>.github.io/ubc-schedule-visualizer/
  // so assets must be referenced relative to that sub-path, otherwise GitHub
  // returns the HTML 404 page for /assets/*.js and the browser rejects it with
  // a "text/html" MIME type error.
  base: '/ubc-schedule-visualizer/',
  plugins: [
    react(),
    babel({ presets: [reactCompilerPreset()] })
  ],
})
