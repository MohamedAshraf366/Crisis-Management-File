/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{js,ts,jsx,tsx}"],
  theme: {
    extend: {
      colors: {
        // The user's palette — page background is now a soft neutral
        // off-white (#F7F6F2) instead of the yellow cream, so it is
        // easy on the eyes; orange/gold/sky accents are unchanged.
        cream: "#F7F6F2", // page background (neutral warm off-white)
        skyblue: "#9CC6DB",
        burnt: "#CF4B00",
        sand: "#DDBA7D",
        // Derived tones (same hues, for contrast and structure only):
        card: "#FFFFFF", // white card surface on the neutral page
        sandline: "#E9DCC0", // soft hairline border (gold, lightened)
        burntdeep: "#A63E00", // darkened burnt orange — readable text on white
        skdeep: "#2E6B8A", // darkened sky blue — readable text on white
        skywash: "#E7F0F6", // pale sky tint for table headers / info surfaces
        chipcream: "#F4F3F0", // neutral light-gray chip surface
      },
      boxShadow: {
        card: "0 1px 2px rgba(30, 41, 59, 0.06), 0 12px 32px rgba(30, 41, 59, 0.10)",
        tile: "0 1px 2px rgba(30, 41, 59, 0.07), 0 4px 16px rgba(30, 41, 59, 0.07)",
      },
    },
  },
  plugins: [],
};
