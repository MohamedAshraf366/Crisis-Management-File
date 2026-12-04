/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{js,ts,jsx,tsx}"],
  theme: {
    extend: {
      colors: {
        // The user's four colours — distribution redesigned, palette kept.
        cream: "#FCF6D9",
        skyblue: "#9CC6DB",
        burnt: "#CF4B00",
        sand: "#DDBA7D",
        // Derived tones (same hues, for contrast and structure only):
        card: "#FFFDF4", // warm near-white card surface on the cream page
        sandline: "#E9DCC0", // soft hairline border (gold, lightened)
        burntdeep: "#A63E00", // darkened burnt orange — readable text on cream/white
        skdeep: "#2E6B8A", // darkened sky blue — readable text on white
        skywash: "#E7F0F6", // pale sky tint for table headers / info surfaces
        chipcream: "#FFFBEF", // pale cream chip surface
      },
      boxShadow: {
        card: "0 1px 2px rgba(120, 85, 20, 0.06), 0 12px 32px rgba(120, 85, 20, 0.10)",
        tile: "0 1px 2px rgba(120, 85, 20, 0.07), 0 4px 16px rgba(120, 85, 20, 0.07)",
      },
    },
  },
  plugins: [],
};
