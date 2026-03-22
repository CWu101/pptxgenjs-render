import React from "react";
import {
  DEFAULT_PPT_DSL,
  PPTPreview,
  downloadPresentation,
  evaluateDsl,
} from "../../src";

type GenerationState = "idle" | "streaming" | "done" | "error";

type AnthropicStreamEvent = {
  type?: string;
  delta?: {
    type?: string;
    text?: string;
  };
  error?: {
    message?: string;
  };
};

const DSL_RULES = `You generate only valid Presentation DSL for pptgenjs-render.

Rules:
- Return only TSX source code for the DSL. No markdown fences. No explanation.
- The final output must be a single valid module that starts with: export default (
- Do not use import statements.
- Use only these JSX primitives: Presentation, MasterSlide, Slide, Text, Text.Link, Text.Bullet, Shape, Image, Table, Table.Cell, Line.
- Keep the output compatible with browser evaluation. Do not reference unavailable globals.
- Use ASCII only.
- Prefer a 16x9 deck with 3 to 6 slides unless the user asks otherwise.
- Make the first slide visually polished.
- Use supported style props only.
- For images, prefer data URIs only if you generate them inline; otherwise avoid images.
- The output must stay syntactically valid as it streams toward completion.`;

const DEFAULT_USER_PROMPT =
  "Create a short investor update deck for an AI presentation tool startup. Use a warm orange visual theme, one polished title slide, then 3 concise content slides.";

const DEFAULT_BASE_URL = "https://api.anthropic.com";
const DEFAULT_MODEL = "claude-sonnet-4-5";
const ANTHROPIC_VERSION = "2023-06-01";

const joinSystemPrompt = (extraRules: string) =>
  extraRules.trim() ? `${DSL_RULES}\n\nAdditional rules:\n${extraRules.trim()}` : DSL_RULES;

const normalizeBaseUrl = (baseUrl: string) =>
  baseUrl.trim().replace(/\/+$/, "");

const extractEventPayloads = (
  pending: string
): { events: string[]; rest: string } => {
  const normalized = pending.replace(/\r\n/g, "\n");
  const parts = normalized.split("\n\n");
  if (parts.length === 1) {
    return { events: [], rest: normalized };
  }
  return {
    events: parts.slice(0, -1),
    rest: parts[parts.length - 1],
  };
};

const parseSseEvent = (block: string): AnthropicStreamEvent | null => {
  const dataLines = block
    .split("\n")
    .filter((line) => line.startsWith("data:"))
    .map((line) => line.slice(5).trim())
    .filter(Boolean);

  if (!dataLines.length) {
    return null;
  }

  const dataText = dataLines.join("\n");
  if (dataText === "[DONE]") {
    return { type: "done" };
  }

  try {
    return JSON.parse(dataText) as AnthropicStreamEvent;
  } catch {
    return null;
  }
};

const cleanStreamedDsl = (raw: string) => {
  const trimmed = raw.trimStart();
  const fenceMatch = trimmed.match(/```(?:tsx|jsx|typescript)?\n([\s\S]*)$/i);
  if (fenceMatch) {
    return fenceMatch[1].replace(/\n```[\s\S]*$/, "").trim();
  }

  const exportIndex = trimmed.indexOf("export default");
  if (exportIndex >= 0) {
    return trimmed.slice(exportIndex);
  }

  const presentationIndex = trimmed.indexOf("<Presentation");
  if (presentationIndex >= 0) {
    return `export default (\n${trimmed.slice(presentationIndex)}`;
  }

  return raw;
};

async function streamAnthropicDsl(options: {
  apiKey: string;
  baseUrl: string;
  model: string;
  userPrompt: string;
  systemPrompt: string;
  signal: AbortSignal;
  onText: (chunk: string) => void;
}) {
  const response = await fetch(`${normalizeBaseUrl(options.baseUrl)}/v1/messages`, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-api-key": options.apiKey,
      "anthropic-version": ANTHROPIC_VERSION
    },
    body: JSON.stringify({
      model: options.model,
      max_tokens: 4096,
      stream: true,
      system: options.systemPrompt,
      messages: [
        {
          role: "user",
          content: options.userPrompt,
        },
      ],
    }),
    signal: options.signal,
  });

  if (!response.ok) {
    const text = await response.text();
    throw new Error(text || `Anthropic request failed with ${response.status}`);
  }

  if (!response.body) {
    throw new Error("Streaming response body was empty.");
  }

  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let pending = "";

  while (true) {
    const { value, done } = await reader.read();
    if (done) {
      break;
    }

    pending += decoder.decode(value, { stream: true });
    const { events, rest } = extractEventPayloads(pending);
    pending = rest;

    for (const eventText of events) {
      const payload = parseSseEvent(eventText);
      if (!payload) {
        continue;
      }
      if (payload.type === "error") {
        throw new Error(payload.error?.message || "Anthropic stream error");
      }
      if (
        payload.type === "content_block_delta" &&
        payload.delta?.type === "text_delta" &&
        payload.delta.text
      ) {
        options.onText(payload.delta.text);
      }
    }
  }
}

export function App() {
  const [baseUrl, setBaseUrl] = React.useState(DEFAULT_BASE_URL);
  const [apiKey, setApiKey] = React.useState("");
  const [model, setModel] = React.useState(DEFAULT_MODEL);
  const [extraRules, setExtraRules] = React.useState(
    "Keep each slide concise. Use a premium editorial tone. Avoid unsupported props."
  );
  const [userPrompt, setUserPrompt] = React.useState(DEFAULT_USER_PROMPT);
  const [dsl, setDsl] = React.useState(DEFAULT_PPT_DSL);
  const [rawStream, setRawStream] = React.useState("");
  const [status, setStatus] = React.useState<GenerationState>("idle");
  const [error, setError] = React.useState<string | null>(null);
  const abortRef = React.useRef<AbortController | null>(null);

  const effectiveSystemPrompt = React.useMemo(
    () => joinSystemPrompt(extraRules),
    [extraRules]
  );

  const handleGenerate = async () => {
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;
    setStatus("streaming");
    setError(null);
    setRawStream("");
    setDsl("");

    try {
      let streamed = "";
      await streamAnthropicDsl({
        apiKey: apiKey.trim(),
        baseUrl,
        model: model.trim(),
        userPrompt,
        systemPrompt: effectiveSystemPrompt,
        signal: controller.signal,
        onText: (chunk) => {
          streamed += chunk;
          setRawStream(streamed);
          setDsl(cleanStreamedDsl(streamed));
        },
      });
      setStatus("done");
    } catch (caught) {
      if (controller.signal.aborted) {
        setStatus("idle");
        return;
      }
      setStatus("error");
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      if (abortRef.current === controller) {
        abortRef.current = null;
      }
    }
  };

  const handleStop = () => {
    abortRef.current?.abort();
    abortRef.current = null;
    setStatus("idle");
  };

  const handleDownload = async () => {
    const presentation = evaluateDsl(dsl);
    await downloadPresentation(presentation, "llm-generated-deck.pptx");
  };

  const canGenerate =
    status !== "streaming" &&
    apiKey.trim().length > 0 &&
    baseUrl.trim().length > 0 &&
    model.trim().length > 0 &&
    userPrompt.trim().length > 0;

  return (
    <main className="app-shell">
      <section className="hero">
        <p className="eyebrow">llm example</p>
        <h1>Stream Presentation DSL from an Anthropic-compatible endpoint</h1>
        <p className="lede">
          This example injects DSL rules into the system prompt, streams text
          deltas from the Messages API, updates the DSL in state, and renders
          the deck live with <code>PPTPreview</code>.
        </p>
      </section>

      <section className="workspace">
        <article className="panel controls-panel">
          <header className="panel-header">Connection and Prompt</header>

          <div className="form-grid">
            <label className="field">
              <span>Base URL</span>
              <input
                value={baseUrl}
                onChange={(event) => setBaseUrl(event.target.value)}
                placeholder="https://api.anthropic.com"
              />
            </label>

            <label className="field">
              <span>Model</span>
              <input
                value={model}
                onChange={(event) => setModel(event.target.value)}
                placeholder="claude-sonnet-4-5"
              />
            </label>

            <label className="field field-full">
              <span>API Key</span>
              <input
                type="password"
                value={apiKey}
                onChange={(event) => setApiKey(event.target.value)}
                placeholder="sk-ant-..."
              />
            </label>

            <label className="field field-full">
              <span>User Prompt</span>
              <textarea
                value={userPrompt}
                onChange={(event) => setUserPrompt(event.target.value)}
                rows={6}
              />
            </label>

            <label className="field field-full">
              <span>Extra System Rules</span>
              <textarea
                value={extraRules}
                onChange={(event) => setExtraRules(event.target.value)}
                rows={5}
              />
            </label>

            <label className="field field-full">
              <span>Injected System Prompt</span>
              <textarea value={effectiveSystemPrompt} rows={14} readOnly />
            </label>
          </div>

          <div className="actions">
            <button
              type="button"
              className="primary-button"
              onClick={handleGenerate}
              disabled={!canGenerate}
            >
              {status === "streaming" ? "Streaming..." : "Generate DSL"}
            </button>
            <button
              type="button"
              className="secondary-button"
              onClick={handleStop}
              disabled={status !== "streaming"}
            >
              Stop
            </button>
            <button
              type="button"
              className="secondary-button"
              onClick={handleDownload}
              disabled={!dsl.trim()}
            >
              Download PPTX
            </button>
          </div>

          <div className="meta-strip">
            <span>Status: {status}</span>
            <span>Anthropic version: {ANTHROPIC_VERSION}</span>
          </div>

          {error ? <div className="error-box">{error}</div> : null}
          <div className="notice-box">
            Browser-side API keys are sensitive. A proxy is safer for production,
            but this example intentionally exposes the raw streaming flow.
          </div>
        </article>

        <article className="panel">
          <header className="panel-header">DSL Stream</header>
          <textarea
            className="dsl-output"
            value={dsl}
            onChange={(event) => setDsl(event.target.value)}
            spellCheck={false}
          />
        </article>

        <article className="panel">
          <header className="panel-header">Live Preview</header>
          <div className="preview-shell">
            <PPTPreview
              dsl={dsl}
              fallback={<div className="muted-copy">Waiting for valid DSL...</div>}
              renderError={(previewError) => (
                <div className="error-box">{previewError.message}</div>
              )}
              slideStyle={{
                borderRadius: 20,
                boxShadow: "0 22px 50px rgba(42, 35, 22, 0.12)",
              }}
            />
          </div>
        </article>

        <article className="panel">
          <header className="panel-header">Raw Stream</header>
          <textarea
            className="raw-output"
            value={rawStream}
            readOnly
            spellCheck={false}
          />
        </article>
      </section>
    </main>
  );
}
