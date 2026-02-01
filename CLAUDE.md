# CLAUDE.md - ComparAsso

## Project Overview

ComparAsso is a French-language React SPA for tracking and benchmarking fundraising campaigns across nonprofit associations. It provides dashboards, comparative charts, projections, and data import/export functionality. Deployed on Vercel at `https://testludo.vercel.app/`.

## Tech Stack

- **Framework**: React 18.2 (functional components, hooks only)
- **Build Tool**: Vite 5.0 (dev server on port 3000)
- **Backend**: Firebase Firestore (real-time listeners via `onSnapshot`)
- **AI Integration**: Cloudflare Worker proxy to Claude Sonnet API for image analysis
- **Libraries**: `html2canvas` (screenshot capture), `xlsx` (Excel import/export)
- **Language**: JavaScript (ES6+ with JSX, no TypeScript compilation)
- **Styling**: Inline CSS-in-JS objects + global CSS in `src/styles/index.css`
- **Font**: Inter (loaded via Google Fonts in `index.html`)

## Commands

```bash
npm install       # Install dependencies
npm run dev       # Start dev server (port 3000, auto-opens browser)
npm run build     # Production build to dist/
npm run preview   # Preview production build locally
```

No test framework is configured. No linter or formatter is configured.

## Project Structure

```
comparasso/
├── src/
│   ├── App.jsx          # Monolithic main component (~5000 lines, all app logic)
│   ├── main.jsx         # React entry point (renders <App /> into #root)
│   ├── firebase.js      # Firebase config and Firestore db export
│   └── styles/
│       └── index.css    # Global CSS reset, animations, scrollbar styles
├── index.html           # HTML entry point (lang="fr")
├── 404.html             # SPA redirect fallback for Vercel
├── package.json         # ES module type, dependencies
├── vite.config.js       # Vite config with React plugin
└── README.md            # French-language project docs
```

## Architecture & Key Patterns

### Single-Component Architecture

The entire application lives in `src/App.jsx` as one large `App()` function component. There are no separate component files, no routing library, and no state management library.

### State Management

- All state is managed via `useState` hooks at the top of `App()` (250+ state variables)
- Navigation is state-driven via `activeTab` (values: `graphiques`, `import`, `addstats`, `associations`, `comparatifs`, `benchmark`, `projections`)
- Multi-step wizards use step counters (e.g., `dashboardStep`, `projectionStep`, `benchmarkStep`, `importStep`, `addStatsStep`)
- Local persistence: `localStorage` key `benchmark_associations` for client-side association data

### Tabs / Navigation Sections

| `activeTab` value | Purpose |
|---|---|
| `graphiques` | Dashboard with charts (multi-step: client selection, campaign selection, dashboard view) |
| `import` | Import benchmark data from images or Excel |
| `addstats` | Add statistics for associations (multi-step wizard with image/manual entry) |
| `associations` | CRUD management of association records |
| `comparatifs` | Comparative views across associations |
| `benchmark` | Benchmark analysis and comparison |
| `projections` | Fundraising projection calculations |

### Firebase / Firestore

Two Firestore collections:

1. **`benchmarks`** - Benchmark records, ordered by `date` desc, limited to 50
2. **`associations_data`** - Association data with nested `campagnes` object structure:
   - Fields: `nom`, `nomNormalized`, `secteur`, `campagnes`, `createdAt`, `lastUpdate`, `createdBy`
   - Campaign types: `fa`, `ifi`, `annuelle` (each containing yearly `collecte` and `dons` fields)

Real-time listeners are set up in `useEffect` hooks via `onSnapshot`. Both collections use `onSnapshot` for live updates.

Firebase config is in `src/firebase.js` (project: `test-asso-46e78`).

### AI Image Analysis

Three functions call a Cloudflare Worker proxy (`https://misty-tooth-478d.sallitucludo.workers.dev`) that forwards requests to the Claude Sonnet API:

- `analyzeImage()` - Benchmark image analysis
- `analyzeAddStatsImage()` - Stats addition image analysis
- `analyzeExcelFile()` - Excel file analysis via AI

All use model `claude-sonnet-4-20250514` with max 4000 tokens.

### Data Model

Predefined categories: `Aide internationale`, `Catholique`, `Medecin et secourisme`, `Enfance`, `Social`, `Protection animale`

19 initial associations are hardcoded in `INITIAL_ASSOCIATIONS` with fields: `id`, `userId`, `nom`, `categorie`, `typeCollecte`, `collecte2024`, `dons2024`, `collecte2025`, `dons2025`.

### Formatting Utilities (top-level functions)

- `formatMontant(montant)` - Full French locale currency format (e.g., "1 234 567 EUR")
- `formatMontantShort(montant)` - Abbreviated format (K EUR / M EUR)
- `formatNumber(num)` - French locale number formatting
- `calcEvolution(ancien, nouveau)` - Percentage change calculation
- `onlyNumbers(e)` - Keyboard event handler restricting input to digits

### Authentication

Simple hardcoded credential check (no Firebase Auth):
- Admin: `admin@collecte.fr` / `admin`
- User: `user` / `user`

### Styling Conventions

- Inline styles via JavaScript objects throughout `App.jsx` (no CSS modules, no styled-components)
- Dark gradient theme by default (`#0a0a1a` to `#1a1a3e`)
- Presentation mode toggles: `presentationMode` and `presentationLight` for light theme
- Global animations defined in `src/styles/index.css`: `fadeIn`, `slideUp`, `pulse`, `spin`, `shimmer`, `glow`, `modalPulse`, `shake`, `float1`, `float2`, `particle`

## Development Guidelines

### When Modifying This Codebase

1. **All UI changes go in `src/App.jsx`** - There is only one component file. New features are added as conditional blocks within the existing JSX, gated by `activeTab` or step states.

2. **State variables go at the top of `App()`** - Follow the existing pattern of declaring `useState` hooks grouped by feature area with French comments.

3. **Styles are inline** - Use JavaScript style objects directly on elements. Only global resets and animations go in `src/styles/index.css`.

4. **French language throughout** - All UI text, variable names for domain concepts, comments, and user-facing strings are in French. Keep this convention.

5. **No component extraction assumed** - The codebase intentionally uses a monolithic structure. Do not refactor into separate components unless explicitly requested.

6. **Firestore operations** - Use the imported Firestore functions (`addDoc`, `updateDoc`, `deleteDoc`, `getDocs`, `onSnapshot`). Always import `db` from `./firebase`.

7. **Numeric inputs** - Use the `onlyNumbers` handler on `onKeyDown` to restrict input to digits.

8. **Currency formatting** - Use `formatMontant()` for full display, `formatMontantShort()` for compact display.

9. **No tests exist** - There is no test framework. Changes cannot be verified via automated tests.

10. **No linting/formatting** - No ESLint or Prettier configured. Follow the existing code style (single quotes for strings, semicolons, 2-space indentation).

### Deployment

- Production is on **Vercel** (auto-deploys from connected repo)
- Build output goes to `dist/`
- `404.html` handles SPA client-side routing fallback via meta refresh redirect
