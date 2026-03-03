/** @type {import('tailwindcss').Config} */
module.exports = {
  content: [
    "./templates/**/*.html",
    "./static/**/*.js"
  ],
  theme: {
    extend: {},
  },
  plugins: [
    require("daisyui")
  ],
  daisyui: {
    themes: [
      {
        custom: {
          "primary": "#3b82f6",      // blue-500
          "secondary": "#f59e0b",    // amber-500
          "accent": "#10b981",       // emerald-500
          "neutral": "#374151",      // gray-700
          "base-100": "#ffffff",     // white
          "base-200": "#f3f4f6",     // gray-100
          "base-300": "#e5e7eb",     // gray-200
          "info": "#0ea5e9",         // sky-500
          "success": "#22c55e",      // green-500
          "warning": "#f59e0b",      // amber-500
          "error": "#ef4444",        // red-500
        },
      },
      "light",
      "dark",
    ],
    base: true,
    styled: true,
    utils: true,
  }
}
