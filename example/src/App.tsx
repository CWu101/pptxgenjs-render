import React from "react";
import {
  PPTPreview,
  downloadPresentation,
  evaluateDsl,
} from "../../src";

const starterDsl = `export default (
  <Presentation
    layout="16x9"
    title="Example Deck"
    author="pptgenjs-render"
    company="Open Demo Studio"
    subject="JSX DSL showcase"
  >
    <MasterSlide
      name="demo-master"
      style={{
        backgroundColor: "#FFFBF5",
      }}
    >
      <Shape
        type="rect"
        style={{
          x: 0,
          y: 0,
          w: 10,
          h: 0.3,
          backgroundColor: "#9A3412",
        }}
      />
      <Shape
        type="rect"
        style={{
          x: 0.62,
          y: 5.06,
          w: 8.76,
          h: 0.06,
          backgroundColor: "rgba(154,52,18,0.14)",
        }}
      />
    </MasterSlide>

    <Slide
      masterName="demo-master"
      style={{
        backgroundColor: "#FFF8F1",
      }}
      notes="Cover slide rendered from JSX DSL text."
    >
      <Shape
        type="ellipse"
        style={{
          x: 6.55,
          y: 0.72,
          w: 2.24,
          h: 2.24,
          backgroundColor: "rgba(251,146,60,0.22)",
          borderColor: "#FB923C",
          borderWidth: 1.2,
        }}
      />

      <Shape
        type="rect"
        style={{
          x: 6.12,
          y: 3.18,
          w: 2.92,
          h: 1.06,
          backgroundColor: "#FFF1E6",
          borderColor: "#FDBA74",
          borderWidth: 1,
        }}
      >
        PPTPreview
      </Shape>

      <Image
        src={{
          kind: "data",
          data: "image/svg+xml;utf8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 240 240'%3E%3Cdefs%3E%3ClinearGradient id='g' x1='0' x2='1' y1='0' y2='1'%3E%3Cstop offset='0%25' stop-color='%23FB923C'/%3E%3Cstop offset='100%25' stop-color='%23FCD34D'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='240' height='240' rx='40' fill='url(%23g)'/%3E%3Cpath d='M58 154c16-50 48-88 88-88 26 0 49 11 67 34' fill='none' stroke='%239A3412' stroke-width='16' stroke-linecap='round'/%3E%3Ccircle cx='95' cy='102' r='18' fill='rgba(255,255,255,0.9)'/%3E%3Ccircle cx='146' cy='140' r='42' fill='rgba(255,255,255,0.78)'/%3E%3C/svg%3E"
        }}
        style={{
          x: 6.86,
          y: 1.02,
          w: 1.62,
          h: 1.62,
          sizing: { fit: "cover", imageWidth: 1.62, imageHeight: 1.62 },
        }}
      />

      <Text
        style={{
          x: 0.76,
          y: 0.78,
          w: 5.8,
          h: 0.84,
          fontSize: 32,
          bold: true,
          color: "#7C2D12",
        }}
      >
        JSX DSL for Slides
      </Text>

      <Text
        style={{
          x: 0.8,
          y: 1.72,
          w: 5.1,
          h: 1.1,
          fontSize: 18,
          color: "#7C2D12",
          lineSpacing: 21,
        }}
      >
        Build presentation layouts with React-style primitives, preview them in
        the browser, and export real PPTX files.
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 3.18,
          w: 4.95,
          h: 1.36,
          fontSize: 16,
          color: "#9A3412",
        }}
      >
        <Text.Bullet>Presentation DSL lives in external React state.</Text.Bullet>
        <Text.Bullet>Each following slide focuses on one element.</Text.Bullet>
        <Text.Bullet>
          Export is powered by{" "}
          <Text.Link url="https://gitbrent.github.io/PptxGenJS/docs/">
            PptxGenJS
          </Text.Link>
          .
        </Text.Bullet>
      </Text>

      <Line
        x1={6.0}
        y1={4.5}
        x2={9.0}
        y2={4.5}
        style={{ color: "#FB923C", width: 2 }}
      />
    </Slide>

    <Slide masterName="demo-master" notes="Text element example.">
      <Text
        style={{
          x: 0.76,
          y: 0.76,
          w: 5.4,
          h: 0.7,
          fontSize: 24,
          bold: true,
          color: "#9A3412",
        }}
      >
        Text
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 1.56,
          w: 7.2,
          h: 0.5,
          fontSize: 18,
          color: "#7C2D12",
        }}
      >
        Plain text, bullets, links, and inline formatting all pass through the
        same text pipeline.
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 2.2,
          w: 3.9,
          h: 1.7,
          fontSize: 17,
          color: "#7C2D12",
        }}
      >
        <Text.Bullet>Bulleted lists are easy to compose.</Text.Bullet>
        <Text.Bullet>
          Links can target a{" "}
          <Text.Link url="https://react.dev/">URL</Text.Link>.
        </Text.Bullet>
        <Text.Bullet>Spacing and font styles are configurable.</Text.Bullet>
      </Text>

      <Text
        style={{
          x: 5.18,
          y: 2.24,
          w: 3.1,
          h: 1.3,
          fontSize: 18,
          color: "#431407",
          backgroundColor: "rgba(251,146,60,0.12)",
        }}
      >
        Water is H<Text style={{ fontSize: 12, subscript: true }}>2</Text>O.
        E = mc<Text style={{ fontSize: 12, superscript: true }}>2</Text>.
      </Text>
    </Slide>

    <Slide masterName="demo-master" notes="Shape element example.">
      <Text
        style={{
          x: 0.76,
          y: 0.76,
          w: 5.4,
          h: 0.7,
          fontSize: 24,
          bold: true,
          color: "#9A3412",
        }}
      >
        Shape
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 1.56,
          w: 7.2,
          h: 0.5,
          fontSize: 18,
          color: "#7C2D12",
        }}
      >
        Shapes can act as pure visuals or as labeled blocks with text content.
      </Text>

      <Shape
        type="rect"
        style={{
          x: 0.92,
          y: 2.26,
          w: 2.1,
          h: 1.26,
          backgroundColor: "#FED7AA",
          borderColor: "#F97316",
          borderWidth: 1,
        }}
      >
        Rect
      </Shape>

      <Shape
        type="ellipse"
        style={{
          x: 3.58,
          y: 2.08,
          w: 1.78,
          h: 1.78,
          backgroundColor: "rgba(251,146,60,0.22)",
          borderColor: "#EA580C",
          borderWidth: 1.2,
        }}
      />

      <Shape
        type="rect"
        style={{
          x: 6.08,
          y: 2.18,
          w: 2.16,
          h: 1.54,
          backgroundColor: "#FFF1E6",
          borderColor: "#FDBA74",
          borderWidth: 1,
        }}
      >
        Text in shape
      </Shape>
    </Slide>

    <Slide masterName="demo-master" notes="Image element example.">
      <Text
        style={{
          x: 0.76,
          y: 0.76,
          w: 5.4,
          h: 0.7,
          fontSize: 24,
          bold: true,
          color: "#9A3412",
        }}
      >
        Image
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 1.56,
          w: 7.2,
          h: 0.5,
          fontSize: 18,
          color: "#7C2D12",
        }}
      >
        Images accept local paths or data URIs and can use contain, cover, or crop sizing.
      </Text>

      <Image
        src={{
          kind: "data",
          data: "image/svg+xml;utf8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 440 280'%3E%3Cdefs%3E%3ClinearGradient id='sky' x1='0' x2='0' y1='0' y2='1'%3E%3Cstop offset='0%25' stop-color='%23FED7AA'/%3E%3Cstop offset='100%25' stop-color='%23FFF7ED'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='440' height='280' rx='26' fill='url(%23sky)'/%3E%3Cpath d='M0 210c54-30 100-45 143-45 50 0 90 14 127 44 31-22 71-33 120-33 19 0 36 2 50 6v98H0z' fill='%23FDBA74'/%3E%3Ccircle cx='346' cy='74' r='34' fill='rgba(255,255,255,0.7)'/%3E%3Cpath d='M92 208l68-88 42 50 44-34 62 72H92z' fill='%23C2410C' opacity='0.86'/%3E%3C/svg%3E"
        }}
        style={{
          x: 1.2,
          y: 2.16,
          w: 3.1,
          h: 2,
          sizing: { fit: "contain", imageWidth: 3.1, imageHeight: 2 },
        }}
      />

      <Image
        src={{
          kind: "data",
          data: "image/svg+xml;utf8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 440 280'%3E%3Crect width='440' height='280' rx='28' fill='%23FFF1E6'/%3E%3Crect x='30' y='28' width='380' height='224' rx='22' fill='%23FB923C'/%3E%3Cpath d='M72 188c28-46 68-74 114-74 35 0 67 12 97 40 18-12 41-18 69-18 28 0 54 8 78 24' fill='none' stroke='white' stroke-width='16' stroke-linecap='round'/%3E%3Ccircle cx='146' cy='110' r='24' fill='rgba(255,255,255,0.84)'/%3E%3C/svg%3E"
        }}
        style={{
          x: 5.12,
          y: 2.16,
          w: 3.1,
          h: 2,
          sizing: { fit: "cover", imageWidth: 3.1, imageHeight: 2 },
        }}
      />
    </Slide>

    <Slide masterName="demo-master" notes="Table element example.">
      <Text
        style={{
          x: 0.76,
          y: 0.76,
          w: 5.4,
          h: 0.7,
          fontSize: 24,
          bold: true,
          color: "#9A3412",
        }}
      >
        Table
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 1.56,
          w: 7.2,
          h: 0.5,
          fontSize: 18,
          color: "#7C2D12",
        }}
      >
        Tables support plain strings, styled cells, and cell spans.
      </Text>

      <Table
        rows={[
          [
            <Table.Cell style={{ x: 0, y: 0, w: 0, h: 0, bold: true, color: "#7C2D12" }}>
              Metric
            </Table.Cell>,
            <Table.Cell style={{ x: 0, y: 0, w: 0, h: 0, bold: true, color: "#7C2D12" }}>
              Q1
            </Table.Cell>,
            <Table.Cell style={{ x: 0, y: 0, w: 0, h: 0, bold: true, color: "#7C2D12" }}>
              Q2
            </Table.Cell>,
            <Table.Cell style={{ x: 0, y: 0, w: 0, h: 0, bold: true, color: "#7C2D12" }}>
              Q3
            </Table.Cell>,
          ],
          ["Revenue", "$1.2M", "$1.5M", "$1.9M"],
          ["Users", "12k", "16k", "23k"],
          [
            <Table.Cell
              colSpan={2}
              style={{
                x: 0,
                y: 0,
                w: 0,
                h: 0,
                color: "#9A3412",
                backgroundColor: "rgba(251,146,60,0.12)",
              }}
            >
              Expansion plan approved
            </Table.Cell>,
            "Hiring",
            "On track",
          ],
        ]}
        style={{
          x: 0.92,
          y: 2.2,
          w: 7.6,
          h: 2.2,
          borderColor: "#FDBA74",
          borderWidth: 1,
          margin: 0.1,
        }}
      />
    </Slide>

    <Slide masterName="demo-master" notes="Line element example.">
      <Text
        style={{
          x: 0.76,
          y: 0.76,
          w: 5.4,
          h: 0.7,
          fontSize: 24,
          bold: true,
          color: "#9A3412",
        }}
      >
        Line
      </Text>

      <Text
        style={{
          x: 0.82,
          y: 1.56,
          w: 7.2,
          h: 0.5,
          fontSize: 18,
          color: "#7C2D12",
        }}
      >
        Lines are useful for connectors, dividers, and directional accents.
      </Text>

      <Line x1={1.24} y1={2.42} x2={4.18} y2={2.42} style={{ color: "#F97316", width: 2 }} />
      <Line x1={1.24} y1={3.16} x2={4.18} y2={4.16} style={{ color: "#C2410C", width: 2 }} />
      <Line x1={5.28} y1={2.42} x2={7.88} y2={4.12} style={{ color: "#FB923C", width: 4 }} />
      <Line x1={7.88} y1={2.42} x2={5.28} y2={4.12} style={{ color: "#EA580C", width: 1.5 }} />
    </Slide>
  </Presentation>
);`;

export function App() {
  const [dsl, setDsl] = React.useState(starterDsl);
  const [isDownloading, setIsDownloading] = React.useState(false);
  const [downloadError, setDownloadError] = React.useState<string | null>(null);

  const handleDownload = async () => {
    setIsDownloading(true);
    setDownloadError(null);
    try {
      const presentation = evaluateDsl(dsl);
      await downloadPresentation(presentation, "example-deck.pptx");
    } catch (error) {
      setDownloadError(error instanceof Error ? error.message : String(error));
    } finally {
      setIsDownloading(false);
    }
  };

  return (
    <main className="app-shell">
      <section className="hero">
        <p className="eyebrow">pptgenjs-render example</p>
        <h1>Write JSX DSL text and watch the deck update live</h1>
        <p className="lede">
          This example keeps the presentation DSL in React state, passes it into
          an imported preview component, and generates a PPTX on demand. The
          first slide is styled as a polished cover, and each slide after that
          focuses on one element at a time.
        </p>
      </section>

      <section className="workspace">
        <article className="panel">
          <header className="panel-header">Presentation DSL</header>
          <textarea
            className="dsl-input"
            value={dsl}
            onChange={(event) => setDsl(event.target.value)}
            spellCheck={false}
          />
        </article>

        <article className="panel">
          <header className="panel-header panel-header-row">
            <span>Live preview</span>
            <button
              type="button"
              className="download-button"
              onClick={handleDownload}
              disabled={isDownloading}
            >
              {isDownloading ? "Downloading..." : "Download example"}
            </button>
          </header>
          <div className="preview-shell">
            {downloadError ? <div className="error-box">{downloadError}</div> : null}
            <PPTPreview
              dsl={dsl}
              fallback={<div className="muted-copy">Rendering preview...</div>}
              renderError={(error) => (
                <div className="error-box">{error.message}</div>
              )}
              slideStyle={{
                borderRadius: 18,
                boxShadow: "0 18px 40px rgba(148, 84, 17, 0.12)",
              }}
            />
          </div>
        </article>
      </section>
    </main>
  );
}
