/** @type {import('tailwindcss').Config} */
/* Clinical Pulse — the design system exported from Stitch.
   Colours resolve to CSS variables (see src/index.css) so light/dark flip in one place. */
const v = (name) => "var(--" + name + ")";
export default {
  darkMode: "class",
  content: ["./index.html", "./src/**/*.{js,jsx}"],
  theme: {
    extend: {
      colors: {
        surface: v("surface"),
        "surface-muted": v("surface-muted"),
        "surface-container": v("surface-container"),
        "surface-container-high": v("surface-container-high"),
        "on-surface": v("on-surface"),
        "on-surface-variant": v("on-surface-variant"),
        "clinical-gray": v("clinical-gray"),
        outline: v("outline"),
        "outline-variant": v("outline-variant"),
        "inverse-surface": v("inverse-surface"),
        "inverse-on-surface": v("inverse-on-surface"),
        "nhs-blue": v("nhs-blue"),
        "nhs-dark-blue": v("nhs-dark-blue"),
        "nhs-tint": v("nhs-tint"),
        "on-nhs-tint": v("on-nhs-tint"),
        "primary-fixed": v("primary-fixed"),
        danger: v("danger"),
        "danger-outline": v("danger-outline"),
        "danger-container": v("danger-container"),
        "on-danger-container": v("on-danger-container"),
        warn: v("warn"),
        "warn-outline": v("warn-outline"),
        "warn-container": v("warn-container"),
        "on-warn-container": v("on-warn-container"),
        success: v("success")
      },
      fontFamily: {
        sans: ["Hanken Grotesk", "ui-sans-serif", "system-ui", "sans-serif"],
        mono: ["JetBrains Mono", "ui-monospace", "monospace"]
      },
      fontSize: {
        "headline-lg": ["30px", { lineHeight: "36px", letterSpacing: "-0.02em", fontWeight: "700" }],
        "headline-lg-mobile": ["24px", { lineHeight: "30px", fontWeight: "700" }],
        "headline-md": ["20px", { lineHeight: "28px", fontWeight: "600" }],
        "body-lg": ["18px", { lineHeight: "26px", fontWeight: "400" }],
        "body-md": ["16px", { lineHeight: "24px", fontWeight: "400" }],
        "body-sm": ["14px", { lineHeight: "20px", fontWeight: "400" }],
        "label-caps": ["12px", { lineHeight: "16px", letterSpacing: "0.05em", fontWeight: "600" }],
        "label-status": ["12px", { lineHeight: "16px", fontWeight: "700" }]
      },
      spacing: { xs: "4px", sm: "8px", md: "16px", lg: "24px", xl: "32px" }
    }
  },
  plugins: []
};
