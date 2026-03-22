import React from "react";
import { downloadPresentation } from "../core/renderer";
import { usePresentationDsl } from "../hooks/usePresentationDsl";
import Preview, { PreviewProps } from "./Preview";

export const DEFAULT_PPT_DSL = `export default (
  <Presentation layout="16x9" title="Quarterly Update">
    <Slide
      style={{
        backgroundColor: "#F8FAFC",
      }}
      notes="This slide was generated from JSX DSL text."
    >
      <Text
        style={{
          x: 0.8,
          y: 0.6,
          w: 8.2,
          h: 0.8,
          fontSize: 28,
          bold: true,
          color: "#0F172A",
        }}
      >
        Quarterly Update
      </Text>

      <Text
        style={{
          x: 0.8,
          y: 1.5,
          w: 8.5,
          h: 2.2,
          fontSize: 18,
          color: "#334155",
        }}
      >
        <Text.Bullet>Revenue grew 18% year over year.</Text.Bullet>
        <Text.Bullet>Three new enterprise customers signed.</Text.Bullet>
        <Text.Bullet>Product launch remains on schedule.</Text.Bullet>
      </Text>

      <Shape
        type="rect"
        style={{
          x: 6.8,
          y: 1.3,
          w: 2.0,
          h: 2.0,
          backgroundColor: "#DBEAFE",
          borderColor: "#60A5FA",
          borderWidth: 1,
        }}
      />
    </Slide>
  </Presentation>
);`;

export type PptDslEditorProps = {
  value: string;
  onChange: (nextValue: string) => void;
  fileName?: string;
  scope?: Record<string, unknown>;
  className?: string;
  style?: React.CSSProperties;
  textareaProps?: React.TextareaHTMLAttributes<HTMLTextAreaElement>;
  previewProps?: Omit<PreviewProps, "children">;
  labels?: {
    editor?: string;
    preview?: string;
    download?: string;
  };
};

const panelStyle: React.CSSProperties = {
  border: "1px solid #D7DFE8",
  borderRadius: 12,
  backgroundColor: "#FFFFFF",
  overflow: "hidden",
};

export const PptDslEditor = ({
  value,
  onChange,
  fileName = "presentation.pptx",
  scope,
  className,
  style,
  textareaProps,
  previewProps,
  labels,
}: PptDslEditorProps) => {
  const { element, error, isPending } = usePresentationDsl(value, scope);
  const [isDownloading, setIsDownloading] = React.useState(false);

  const handleDownload = async () => {
    if (!element) {
      return;
    }
    setIsDownloading(true);
    try {
      await downloadPresentation(element, fileName);
    } finally {
      setIsDownloading(false);
    }
  };

  return (
    <div
      className={className}
      style={{
        display: "grid",
        gap: 16,
        gridTemplateColumns: "minmax(320px, 1fr) minmax(320px, 1fr)",
        alignItems: "start",
        ...style,
      }}
    >
      <section style={panelStyle}>
        <header
          style={{
            padding: "12px 16px",
            borderBottom: "1px solid #E2E8F0",
            fontWeight: 600,
            color: "#0F172A",
          }}
        >
          {labels?.editor ?? "JSX DSL"}
        </header>
        <textarea
          value={value}
          onChange={(event) => onChange(event.target.value)}
          spellCheck={false}
          {...textareaProps}
          style={{
            width: "100%",
            minHeight: 480,
            resize: "vertical",
            border: 0,
            outline: "none",
            padding: 16,
            fontFamily:
              'ui-monospace, SFMono-Regular, SF Mono, Menlo, Consolas, monospace',
            fontSize: 14,
            lineHeight: 1.6,
            color: "#0F172A",
            ...textareaProps?.style,
          }}
        />
      </section>

      <section style={panelStyle}>
        <header
          style={{
            padding: "12px 16px",
            borderBottom: "1px solid #E2E8F0",
            fontWeight: 600,
            color: "#0F172A",
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            gap: 12,
          }}
        >
          <span>{labels?.preview ?? "Preview"}</span>
          <button
            type="button"
            onClick={handleDownload}
            disabled={!element || isDownloading}
            style={{
              border: 0,
              borderRadius: 999,
              padding: "10px 14px",
              backgroundColor: !element || isDownloading ? "#94A3B8" : "#0F172A",
              color: "#FFFFFF",
              fontWeight: 600,
              cursor: !element || isDownloading ? "not-allowed" : "pointer",
            }}
          >
            {isDownloading
              ? "Downloading..."
              : labels?.download ?? "Download PPTX"}
          </button>
        </header>

        <div
          style={{
            padding: 16,
            backgroundColor: "#F8FAFC",
            minHeight: 480,
            display: "grid",
            gap: 12,
            alignContent: "start",
          }}
        >
          {error ? (
            <div
              style={{
                borderRadius: 12,
                border: "1px solid #FECACA",
                backgroundColor: "#FEF2F2",
                color: "#991B1B",
                padding: 12,
                whiteSpace: "pre-wrap",
              }}
            >
              {error.message}
            </div>
          ) : null}

          {isPending && !error ? (
            <div style={{ color: "#475569", fontSize: 14 }}>Updating preview...</div>
          ) : null}

          {element ? (
            <Preview {...previewProps}>{element}</Preview>
          ) : (
            <div style={{ color: "#64748B", fontSize: 14 }}>
              Preview will appear here after the DSL evaluates successfully.
            </div>
          )}
        </div>
      </section>
    </div>
  );
};
