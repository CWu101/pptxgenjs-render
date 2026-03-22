import React from "react";
import { transform } from "sucrase";
import {
  Image,
  Line,
  MasterSlide,
  Presentation,
  PresentationProps,
  Shape,
  Slide,
  Table,
  Text,
} from "../core/nodes";

export type DslScope = {
  React: typeof React;
  Presentation: typeof Presentation;
  Slide: typeof Slide;
  MasterSlide: typeof MasterSlide;
  Text: typeof Text;
  Image: typeof Image;
  Shape: typeof Shape;
  Table: typeof Table;
  Line: typeof Line;
} & Record<string, unknown>;

export const createDslScope = (
  overrides: Record<string, unknown> = {}
): DslScope => ({
  React,
  Presentation,
  Slide,
  MasterSlide,
  Text,
  Image,
  Shape,
  Table,
  Line,
  ...overrides,
});

const normalizeDslSource = (source: string) => {
  if (/\bimport\s/.test(source)) {
    throw new Error(
      "DSL runtime does not support import statements. Use the injected JSX primitives instead."
    );
  }

  if (/\bexport\s+default\b/.test(source)) {
    return source.replace(/\bexport\s+default\b/, "module.exports.default =");
  }

  return `module.exports.default = (${source.trim()});`;
};

export const evaluateDsl = (
  source: string,
  scopeOverrides: Record<string, unknown> = {}
): React.ReactElement<PresentationProps> => {
  const scope = createDslScope(scopeOverrides);
  const normalizedSource = normalizeDslSource(source);
  const compiled = transform(normalizedSource, {
    transforms: ["typescript", "jsx"],
    production: true,
  }).code;

  const module = { exports: {} as Record<string, unknown> };
  const exports = module.exports;
  const scopeKeys = Object.keys(scope);
  const scopeValues = Object.values(scope);
  const executor = new Function(
    ...scopeKeys,
    "module",
    "exports",
    `${compiled}
return module.exports.default ?? exports.default;`
  );

  const result = executor(...scopeValues, module, exports);
  if (!React.isValidElement(result)) {
    throw new Error("DSL did not evaluate to a valid React element.");
  }

  return result as React.ReactElement<PresentationProps>;
};
