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
    },
  },
  plugins: [],
};
