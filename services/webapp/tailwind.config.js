/** @type {import('tailwindcss').Config} */
module.exports = {
  content: ["./templates/**/*.html"],
  darkMode: "class",
  theme: {
    extend: {
      colors: {
        bg: "#0d1117",
        surface: "#161b22",
        border: "#30363d",
        accent: "#7c6af7",
        accent2: "#4fc3f7",
        success: "#3fb950",
        warn: "#d29922",
        danger: "#f85149",
      },
    },
  },
  plugins: [],
};
