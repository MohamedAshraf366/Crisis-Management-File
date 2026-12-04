/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{js,ts,jsx,tsx}"],
  theme: {
    extend: {
      colors: {
        cream: "#FCF6D9",
        skyblue: "#9CC6DB",
        burnt: "#CF4B00",
        sand: "#DDBA7D",
      },
      boxShadow: {
        card: "0 1px 3px rgba(120, 85, 20, 0.10), 0 8px 24px rgba(120, 85, 20, 0.08)",
        tile: "0 1px 2px rgba(120, 85, 20, 0.08), 0 4px 14px rgba(120, 85, 20, 0.06)",
      },
    },
  },
  plugins: [],
};
