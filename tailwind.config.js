/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{js,jsx}"],
  theme: {
    extend: {
      fontFamily: {
        display: ["'Clash Display'", "sans-serif"],
        mono: ["'JetBrains Mono'", "monospace"],
        body: ["'Cabinet Grotesk'", "sans-serif"],
      },
      colors: {
        ink: {
          950: "#06070f",
          900: "#0b0d1a",
          800: "#111327",
          700: "#181b33",
          600: "#1f2340",
          500: "#272c50",
        },
        volt: {
          400: "#c8f135",
          500: "#b8e020",
          600: "#9dc918",
        },
        slate: {
          muted: "#6b7280",
          soft: "#9ca3af",
        },
      },
      animation: {
        "fade-up": "fadeUp 0.5s ease both",
        "fade-in": "fadeIn 0.3s ease both",
        spin: "spin 0.7s linear infinite",
        pulse: "pulse 2s cubic-bezier(0.4, 0, 0.6, 1) infinite",
      },
      keyframes: {
        fadeUp: {
          "0%": { opacity: 0, transform: "translateY(16px)" },
          "100%": { opacity: 1, transform: "translateY(0)" },
        },
        fadeIn: {
          "0%": { opacity: 0 },
          "100%": { opacity: 1 },
        },
      },
    },
  },
  plugins: [],
};
