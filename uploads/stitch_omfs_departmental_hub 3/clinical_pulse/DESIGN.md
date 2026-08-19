---
name: Clinical Pulse
colors:
  surface: '#f9f9ff'
  surface-dim: '#d8dae2'
  surface-bright: '#f9f9ff'
  surface-container-lowest: '#ffffff'
  surface-container-low: '#f2f3fb'
  surface-container: '#ecedf6'
  surface-container-high: '#e7e8f0'
  surface-container-highest: '#e1e2ea'
  on-surface: '#191c21'
  on-surface-variant: '#424752'
  inverse-surface: '#2e3037'
  inverse-on-surface: '#eff0f8'
  outline: '#727783'
  outline-variant: '#c2c6d4'
  surface-tint: '#005db6'
  primary: '#00478d'
  on-primary: '#ffffff'
  primary-container: '#005eb8'
  on-primary-container: '#c8daff'
  inverse-primary: '#a9c7ff'
  secondary: '#3d5f92'
  on-secondary: '#ffffff'
  secondary-container: '#a4c5fe'
  on-secondary-container: '#2e5183'
  tertiary: '#43484a'
  on-tertiary: '#ffffff'
  tertiary-container: '#5b6061'
  on-tertiary-container: '#d6dbdc'
  error: '#ba1a1a'
  on-error: '#ffffff'
  error-container: '#ffdad6'
  on-error-container: '#93000a'
  primary-fixed: '#d6e3ff'
  primary-fixed-dim: '#a9c7ff'
  on-primary-fixed: '#001b3d'
  on-primary-fixed-variant: '#00468c'
  secondary-fixed: '#d5e3ff'
  secondary-fixed-dim: '#a8c8ff'
  on-secondary-fixed: '#001b3c'
  on-secondary-fixed-variant: '#234778'
  tertiary-fixed: '#dee3e4'
  tertiary-fixed-dim: '#c2c7c8'
  on-tertiary-fixed: '#171c1e'
  on-tertiary-fixed-variant: '#424849'
  background: '#f9f9ff'
  on-background: '#191c21'
  surface-variant: '#e1e2ea'
  nhs-blue: '#005EB8'
  nhs-bright-blue: '#00A9E0'
  nhs-dark-blue: '#002F5F'
  nhs-emergency-red: '#DA291C'
  nhs-success-green: '#0072CE'
  surface-muted: '#F0F4F5'
  clinical-gray: '#768692'
typography:
  headline-lg:
    fontFamily: Hanken Grotesk
    fontSize: 30px
    fontWeight: '700'
    lineHeight: 36px
    letterSpacing: -0.02em
  headline-lg-mobile:
    fontFamily: Hanken Grotesk
    fontSize: 24px
    fontWeight: '700'
    lineHeight: 30px
  headline-md:
    fontFamily: Hanken Grotesk
    fontSize: 20px
    fontWeight: '600'
    lineHeight: 28px
  body-lg:
    fontFamily: Hanken Grotesk
    fontSize: 18px
    fontWeight: '400'
    lineHeight: 26px
  body-md:
    fontFamily: Hanken Grotesk
    fontSize: 16px
    fontWeight: '400'
    lineHeight: 24px
  body-sm:
    fontFamily: Hanken Grotesk
    fontSize: 14px
    fontWeight: '400'
    lineHeight: 20px
  label-caps:
    fontFamily: JetBrains Mono
    fontSize: 12px
    fontWeight: '600'
    lineHeight: 16px
    letterSpacing: 0.05em
  label-status:
    fontFamily: Hanken Grotesk
    fontSize: 12px
    fontWeight: '700'
    lineHeight: 16px
rounded:
  sm: 0.125rem
  DEFAULT: 0.25rem
  md: 0.375rem
  lg: 0.5rem
  xl: 0.75rem
  full: 9999px
spacing:
  base: 4px
  xs: 4px
  sm: 8px
  md: 16px
  lg: 24px
  xl: 32px
  gutter: 16px
  margin-mobile: 16px
  margin-desktop: 32px
---

## Brand & Style

The design system is engineered for the high-pressure environment of NHS Oral and Maxillofacial Surgery. It prioritizes **high-trust, clinical authority, and rapid information retrieval**. The brand personality is professional and utilitarian, functioning as a "premium native companion" that clinicians can rely on during on-call shifts.

The design style is **Corporate / Modern** with a focus on **Precision Minimalism**. It utilizes a "system-native" approach to ensure the app feels like an integral part of the mobile OS, reducing cognitive load for users who are already managing complex clinical tasks. The aesthetic avoids unnecessary decoration, using white space and NHS Blue to create a calm, organized workspace.

**Key Principles:**
- **Information Density:** Optimized for mobile screens to show rota shifts and handbook entries without excessive scrolling.
- **Visual Validation:** Strong use of status indicators for real-time updates and on-call availability.
- **Accessibility:** AA-compliant contrast ratios to ensure legibility under harsh hospital lighting or during late-night shifts.

## Colors

The palette is anchored by **NHS Blue (#005EB8)**, establishing immediate institutional trust and recognition. 

- **Primary:** NHS Blue is used for critical actions, headers, and primary branding.
- **Secondary:** A deeper navy is reserved for text hierarchy and secondary navigation elements to maintain high contrast.
- **Neutral:** A range of cool grays (based on the NHS "Slate" and "Pale Grey" palettes) provides depth without introducing visual noise.
- **Functional:** Red is used strictly for urgent alerts or emergency guidelines; green is used for teaching confirmations or "on-time" rota status.

The default mode is **Light**, reflecting a clean, sterile clinical environment, though the high-contrast secondary colors ensure readability in low-light conditions.

## Typography

This design system uses **Hanken Grotesk** as the primary typeface. It is a sharp, contemporary sans-serif that offers excellent legibility on mobile displays and conveys a precise, modern medical feel.

**JetBrains Mono** is introduced as a secondary font for specific labels, such as rota time-slots, clinical codes, or version numbers in the handbook. This monospaced font provides clear character distinction, which is vital for preventing data entry errors in a surgical context.

**Scaling Rules:**
- On mobile, headlines scale down to prevent awkward line breaks in narrow clinical tables.
- Body text maintains a minimum of 16px for primary information to ensure accessibility for all staff members.

## Layout & Spacing

The layout utilizes a **4px base unit** rhythm, consistent with modern utility-first frameworks. 

- **Grid:** A fluid 12-column grid is used for desktop/tablet, while mobile views rely on a single-column stack with 16px side margins.
- **Rota Layouts:** Shift schedules use a "List-Card" hybrid, where horizontal space is maximized to show the full shift duration and clinician name.
- **Handbook Content:** Long-form text uses a max-width container of 680px on larger screens to maintain an optimal line length for reading surgical SOPs.
- **Touch Targets:** All interactive elements (buttons, navigation tabs) maintain a minimum height of 44px to accommodate rapid use in mobile environments.

## Elevation & Depth

To maintain a "clean and sterile" aesthetic, this design system avoids heavy shadows. Instead, it uses **Tonal Layering** and **Low-Contrast Outlines** to define hierarchy.

- **Surfaces:** The main background is pure white (#FFFFFF). Secondary sections (like the sidebar or the "current shift" highlight) use a subtle tint of NHS Grey (#F0F4F5).
- **Cards:** Cards for teaching schedules and handbook sections use a 1px border (#E8EDEE) rather than a shadow.
- **Active States:** Only high-priority interactive elements (like a "Start Call" button or a floating "New Update" notification) use a subtle, tinted ambient shadow (NHS Blue at 10% opacity) to signify they sit above the main content plane.
- **Modals:** Modals use a background blur (Backdrop Filter) to keep the clinical context visible while focusing the user on the task at hand.

## Shapes

The design system uses **Soft (0.25rem)** roundedness. This subtle rounding provides a modern, approachable feel while maintaining the structured, serious tone required for a surgical application.

- **Buttons & Inputs:** Use the base 4px (0.25rem) radius for a crisp, professional look.
- **Cards & Handbook Sections:** Use 8px (0.5rem) to differentiate large content blocks from small UI controls.
- **Status Pills:** Use a full "Pill" shape (999px) for "Live" or "On-Call" indicators to distinguish them from interactive buttons.

## Components

### Buttons
Primary buttons are solid NHS Blue with white text. Secondary buttons use an outline style with NHS Blue text. For emergency or "Critical SOPs," buttons may use the NHS Red colorway to grab immediate attention.

### Rota Cards
Rota cards are the core of the app. They must include:
- A left-hand accent border indicating the shift type (e.g., Night, Day, Teaching).
- The clinician's name in `headline-md`.
- Time intervals in `label-caps` using the monospaced font for quick scanning.

### Handbook Sections
Guidelines and SOPs are presented in structured accordion lists or clean cards. Typography within these cards must use a clear hierarchy of `headline-md` for sub-sections and `body-md` for clinical instructions. Links within text must be underlined and in NHS Blue.

### Status Chips
Small, rounded-full badges used to show "Staff Present," "Pending Update," or "Teaching Postponed." These use high-contrast text on light-tinted backgrounds (e.g., dark blue text on a light blue background).

### Input Fields
Inputs are minimal with a 1px border. On focus, the border thickens and changes to NHS Blue. Labels always remain visible above the input field to maintain clinical clarity (no disappearing placeholders).

### Navigation
A bottom navigation bar is used for the mobile app, featuring Lucide icons with 2px stroke widths. The active tab is indicated by an NHS Blue icon and a small dot indicator below it.