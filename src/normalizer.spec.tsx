import React from "react";
import { describe, expect, it } from "vitest";
import {
  normalizeCoordinate,
  normalizeHexColor,
  normalizeHexOrComplexColor,
  normalizeJsx,
  normalizeText,
} from "./core/normalizer";
import { Presentation } from "./core/nodes";

describe("normalizeHexColor", () => {
  it.each([
    "red",
    "#ff0000",
    "#f00",
    "rgb(255, 0, 0)",
    "rgba(255, 0, 0, 0.5)",
  ])("parses %s as red", (value) => {
    expect(normalizeHexColor(value)).toBe("FF0000");
  });
});

describe("normalizeHexOrComplexColor", () => {
  it("returns hex without opacity", () => {
    expect(normalizeHexOrComplexColor("#f00")).toBe("FF0000");
  });

  it.each(["rgba(255, 0, 0, 0.8)", "#ff0000CC"])(
    "parses %s as complex color",
    (value) => {
      expect(normalizeHexOrComplexColor(value)).toMatchObject({
        type: "solid",
        color: "FF0000",
        alpha: 20,
      });
    }
  );
});

describe("normalizeText", () => {
  it("handles text arrays", () => {
    expect(normalizeText(["a", ["nested", [42]], "b"])).toStrictEqual([
      { text: "a", style: {} },
      { text: "nested", style: {} },
      { text: "42", style: {} },
      { text: "b", style: {} },
    ]);
  });
});

describe("normalizeCoordinate", () => {
  it("falls back for null", () => {
    expect(normalizeCoordinate(null, 1)).toBe(1);
  });

  it.each([
    [1, 1],
    ["1%", "1%"],
    ["100%", "100%"],
  ])("normalizes %s", (input, output) => {
    expect(normalizeCoordinate(input as any, 0)).toBe(output);
  });
});

describe("normalizeJsx", () => {
  it("keeps layout", () => {
    expect(normalizeJsx(<Presentation layout="16x10" />)).toMatchObject({
      layout: "16x10",
    });
  });

  it("supports custom layout", () => {
    expect(
      normalizeJsx(<Presentation layout={{ width: 10, height: 15 }} />)
    ).toMatchObject({
      layout: { width: 10, height: 15 },
    });
  });
});
