/** @type {import('tailwindcss').Config} */
module.exports = {
  content: [
    './src/**/*.{ts,tsx,js,jsx,html}'
  ],
  theme: {
    extend: {
      colors: {
        brand: {
          50: '#eff6ff',
          100: '#dbeafe',
          500: '#2563eb',
          600: '#1d4ed8',
          700: '#1e40af'
        },
        ink: '#0f172a'
      },
      boxShadow: {
        soft: '0 18px 45px -24px rgba(15, 23, 42, 0.45)'
      }
    }
  },
  plugins: []
};
