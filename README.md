# Songwriting Studio

A single-file React songwriting workspace with multi-song persistence, generated as a Claude artifact.

## Files

- `songwriting-studio.jsx` — the source React component. Drop it into any Vite / Next / CRA project, import it, and render it.
- `songwriting-studio.html` — the standalone rendered build. Open it directly in a browser to use the app without any toolchain.

## Run it locally (zero-build)

```bash
open songwriting-studio.html
```

That's it — the studio runs entirely client-side and persists data to `localStorage`.

## Embed it in a project

```jsx
import SongwritingStudio from "./songwriting-studio.jsx";

export default function App() {
  return <SongwritingStudio />;
}
```

You'll need React 18+ in scope. The component has no external runtime dependencies beyond React itself.

## Data

All song data is stored locally in your browser under the keys `songStudio_library`, `songStudio_autoSave`, and `__songStudioData`. Nothing is sent to a server. Clearing your browser storage will wipe the library.
