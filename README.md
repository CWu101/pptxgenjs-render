# pptgenjs-render

`pptgenjs-render` is a TypeScript-first React package for authoring PowerPoint decks with a JSX DSL, previewing them in real time, and downloading `.pptx` files from the browser.

## Features

- JSX DSL primitives like `Presentation`, `Slide`, `Text`, `Image`, `Shape`, `Table`, and `Line`
- Pure-text DSL editing with runtime TSX evaluation
- Real-time React preview powered by the same normalized slide model as the PPT renderer
- Browser download helper for `.pptx` export
- TypeScript-friendly public API for building custom editors

## Install

```bash
npm install pptgenjs-render react react-dom
```

## Quick Start

```tsx
import { useState } from "react";
import {
  PPTPreview,
  downloadPresentation,
  evaluateDsl,
} from "pptgenjs-render";

export function Demo() {
  const [dsl, setDsl] = useState(`export default (
    <Presentation layout="16x9">
      <Slide>
        <Text style={{ x: 0.8, y: 0.8, w: 8.4, h: 1 }}>
          Hello PPT
        </Text>
      </Slide>
    </Presentation>
  );`);

  return (
    <>
      <textarea value={dsl} onChange={(e) => setDsl(e.target.value)} />
      <PPTPreview dsl={dsl} />
      <button onClick={() => downloadPresentation(evaluateDsl(dsl), "demo.pptx")}>
        Download
      </button>
    </>
  );
}
```

## Run The Example

```bash
npm install
npm run example:dev
```

The example app lives in `example/` and shows the full controlled workflow:

- JSX DSL pure text stored in React state
- `PPTPreview` imported from the library with `dsl` as a prop
- one-click `.pptx` download via `evaluateDsl()` + `downloadPresentation()`

The DSL text should return a `Presentation`. The simplest format is:

```tsx
export default (
  <Presentation layout="16x9" title="Demo">
    <Slide>
      <Text style={{ x: 0.8, y: 0.8, w: 8.4, h: 1 }}>
        Hello PPT
      </Text>
    </Slide>
  </Presentation>
);
```

## Core Exports

- `Presentation`, `Slide`, `Text`, `Image`, `Shape`, `Table`, `Line`, `MasterSlide`
- `Preview`
- `PPTPreview`
- `render`
- `downloadPresentation`
- `evaluateDsl`
- `usePresentationDsl`
- `PptDslEditor`
- `DEFAULT_PPT_DSL`

## Notes

- Runtime DSL evaluation intentionally does not support `import` statements. The built-in PPT JSX primitives are already injected into scope.
- `PptDslEditor` is controlled, so the DSL text naturally lives in parent React state.
