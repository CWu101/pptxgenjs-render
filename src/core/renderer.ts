import fetch from "cross-fetch";
import type PptxGenJs from "pptxgenjs";
import pptxgen from "pptxgenjs";
import React from "react";
import { PresentationProps } from "./nodes";
import {
  ComplexColor,
  HexColor,
  InternalImage,
  InternalMasterSlide,
  InternalSlide,
  InternalSlideObject,
  InternalTableCell,
  InternalTextPart,
  normalizeJsx,
} from "./normalizer";

type ImageSizing = {
  type: "contain" | "cover" | "crop";
  w: number;
  h: number;
};

const normalizedColorToPptxgenShapeFill = (
  color: HexColor | ComplexColor | null | undefined
): pptxgen.ShapeFillProps | undefined =>
  typeof color === "string"
    ? { color }
    : color
      ? {
          type: color.type,
          color: color.color,
          transparency: color.alpha,
        }
      : undefined;

const renderTextParts = (parts: InternalTextPart[]): PptxGenJs.TextProps[] => {
  const containsBullet = parts.some(({ bullet }) => !!bullet);
  return parts.map(({ style, link, ...part }) => {
    const options: PptxGenJs.TextPropsOptions = {
      ...part,
      ...style,
      hyperlink: link,
      bullet: part.bullet,
      color: style?.color ?? undefined,
    };

    if (containsBullet && !link) {
      options.breakLine = options.breakLine ?? true;
    }

    return {
      text: part.text,
      options,
    };
  });
};

const renderSlideObject = async (
  pres: PptxGenJs,
  slide: PptxGenJs.Slide,
  object: InternalSlideObject
) => {
  if (object.kind === "line") {
    let x: number;
    let w: number;
    let flipH: boolean;
    if (object.x1 < object.x2) {
      x = object.x1;
      w = object.x2 - x;
      flipH = false;
    } else {
      x = object.x2;
      w = object.x1 - x;
      flipH = true;
    }

    let y: number;
    let h: number;
    let flipV: boolean;
    if (object.y1 < object.y2) {
      y = object.y1;
      h = object.y2 - y;
      flipV = false;
    } else {
      y = object.y2;
      h = object.y1 - y;
      flipV = true;
    }

    slide.addShape("line", {
      x,
      y,
      w,
      h,
      flipH,
      flipV,
      line: {
        width: object.style.width ?? undefined,
        color: object.style.color ?? undefined,
      },
    });
    return;
  }

  const { x, y, w, h } = object.style;
  if (object.kind === "text") {
    const { color, verticalAlign, backgroundColor, ...style } = object.style;
    slide.addText(renderTextParts(object.text), {
      ...style,
      x,
      y,
      w,
      h,
      fill: normalizedColorToPptxgenShapeFill(backgroundColor),
      color: color ?? undefined,
      valign: verticalAlign,
      breakLine: true,
    });
    return;
  }

  if (object.kind === "image") {
    const { data, sizing } = await processImageData(object);
    const imageOptions: PptxGenJs.ImageProps = {
      data,
      x,
      y,
      w,
      h,
    };
    if (object.style.sizing && sizing) {
      imageOptions.sizing = sizing;
    }
    slide.addImage(imageOptions);
    return;
  }

  if (object.kind === "shape") {
    const shapeType = pres.ShapeType[object.type];
    const backgroundColor = normalizedColorToPptxgenShapeFill(
      object.style.backgroundColor
    );

    if (object.text) {
      slide.addText(renderTextParts(object.text), {
        shape: shapeType,
        x,
        y,
        w,
        h,
        fill: backgroundColor,
        line: {
          size: object.style.borderWidth ?? undefined,
          color: object.style.borderColor ?? undefined,
        },
        breakLine: true,
      });
    } else {
      slide.addShape(shapeType, {
        x,
        y,
        w,
        h,
        fill: backgroundColor,
        line: {
          size: object.style.borderWidth ?? undefined,
          color: object.style.borderColor ?? undefined,
        },
      });
    }
    return;
  }

  if (object.kind === "table") {
    const mapped: PptxGenJs.TableRow[] = object.rows.map(
      (row: InternalTableCell[]) =>
        row.map((cell: InternalTableCell) => {
          const { color, verticalAlign, backgroundColor, ...style } = cell.style;
          return {
            text: renderTextParts(cell.text),
            options: {
              ...style,
              fill: backgroundColor
                ? normalizedColorToPptxgenShapeFill(backgroundColor)
                : undefined,
              color: color ?? undefined,
              valign: verticalAlign ?? "middle",
              breakLine: true,
              colspan: cell.colSpan,
              rowspan: cell.rowSpan,
            },
          };
        })
    );

    slide.addTable(mapped, {
      x,
      y,
      w,
      h,
      margin: object.style.margin ?? undefined,
      border: {
        type: "solid",
        pt: object.style.borderWidth ?? undefined,
        color: object.style.borderColor ?? undefined,
      },
    });
  }
};

const renderSlide = async (
  pres: PptxGenJs,
  slide: PptxGenJs.Slide,
  node: InternalSlide
) => {
  slide.hidden = node.hidden;
  if (node.backgroundImage?.kind === "data") {
    slide.background = { data: node.backgroundImage.data };
  } else if (node.backgroundImage?.kind === "path") {
    slide.background = { path: node.backgroundImage.path };
  } else if (node.backgroundColor) {
    slide.background = {
      ...normalizedColorToPptxgenShapeFill(node.backgroundColor),
    };
  }

  if (node.notes) {
    slide.addNotes(node.notes);
  }

  return Promise.all(
    node.objects.map((object) => renderSlideObject(pres, slide, object))
  );
};

const renderMasterSlideObject = async (object: InternalSlideObject) => {
  if (object.kind === "line") {
    throw new Error(
      "Lines are not currently supported master slide objects."
    );
  }

  const { x, y, w, h } = object.style;
  if (object.kind === "shape" && object.type === "rect") {
    return {
      rect: {
        x,
        y,
        w,
        h,
        ...(object.style.backgroundColor && {
          fill: normalizedColorToPptxgenShapeFill(object.style.backgroundColor),
        }),
      },
    };
  }

  if (object.kind === "image") {
    const { data, sizing } = await processImageData(object);
    return { image: { x, y, w, h, data, sizing } };
  }

  throw new Error(
    "Unsupported master slide object found. Master slides support a subset of objects."
  );
};

const renderMasterSlide = async (
  node: InternalMasterSlide
): Promise<PptxGenJs.SlideMasterProps> => {
  const masterSlide: PptxGenJs.SlideMasterProps = {
    title: node.name,
  };

  if (node.backgroundImage?.kind === "data") {
    masterSlide.background = { data: node.backgroundImage.data };
  } else if (node.backgroundImage?.kind === "path") {
    masterSlide.background = { path: node.backgroundImage.path };
  } else if (node.backgroundColor) {
    masterSlide.background = normalizedColorToPptxgenShapeFill(
      node.backgroundColor
    );
  } else {
    masterSlide.background = { color: "FFFFFF" };
  }

  masterSlide.objects = (await Promise.all(
    node.objects.map((object) => renderMasterSlideObject(object))
  )) as PptxGenJs.SlideMasterProps["objects"];

  return masterSlide;
};

export interface RenderOptions {
  outputType:
    | "arraybuffer"
    | "base64"
    | "binarystring"
    | "blob"
    | "nodebuffer"
    | "uint8array";
}

const PRESENTATION_METADATA_PROPS = [
  "author",
  "company",
  "revision",
  "subject",
  "title",
] as const;

export const render = async (
  node: React.ReactElement<PresentationProps>,
  opts?: RenderOptions
): Promise<string | Blob | ArrayBuffer | Buffer | Uint8Array> => {
  const normalized = normalizeJsx(node);
  const pres = new pptxgen();

  if (typeof normalized.layout === "object" && Object.keys(normalized.layout).length > 0) {
    const { width = 0, height = 0 } = normalized.layout;
    const name = `customLayout-${width}x${height}`;
    pres.defineLayout({ name, width, height });
    pres.layout = name;
  } else {
    let layout = "LAYOUT_16x9";
    if (normalized.layout === "16x10") {
      layout = "LAYOUT_16x10";
    } else if (normalized.layout === "4x3") {
      layout = "LAYOUT_4x3";
    } else if (normalized.layout === "wide") {
      layout = "LAYOUT_WIDE";
    }
    pres.layout = layout;
  }

  const masterSlides = await Promise.all(
    Object.values(normalized.masterSlides).map((masterSlideNode) =>
      renderMasterSlide(masterSlideNode)
    )
  );

  for (const masterSlide of masterSlides) {
    pres.defineSlideMaster(masterSlide);
  }

  for (const propName of PRESENTATION_METADATA_PROPS) {
    const metadataValue = normalized[propName];
    if (typeof metadataValue === "string") {
      pres[propName] = metadataValue;
    }
  }

  await Promise.all(
    normalized.slides.map((slideNode) => {
      const slide = pres.addSlide({
        ...(slideNode.masterName && { masterName: slideNode.masterName }),
      });
      return renderSlide(pres, slide, slideNode);
    })
  );

  return pres.write({ outputType: opts?.outputType ?? "nodebuffer" });
};

export const renderToBlob = async (
  node: React.ReactElement<PresentationProps>
): Promise<Blob> => render(node, { outputType: "blob" }) as Promise<Blob>;

export const downloadPresentation = async (
  node: React.ReactElement<PresentationProps>,
  fileName = "presentation.pptx"
) => {
  const blob = await renderToBlob(node);
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName.endsWith(".pptx") ? fileName : `${fileName}.pptx`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
};

const processImageData = async (
  object: InternalImage
): Promise<{ data: string; sizing: ImageSizing | undefined }> => {
  const { w, h } = object.style;

  let data = "";
  if (object.src.kind === "data") {
    data = normalizeImageDataUri(object.src.data);
  } else {
    const req = await fetch(object.src.path);
    if ("buffer" in req) {
      const contentType = (req as any).headers.raw()["content-type"][0];
      const buffer: Buffer = await (req as any).buffer();
      data = `data:${contentType};base64,${buffer.toString("base64")}`;
    } else {
      const blob = await req.blob();
      const reader = new FileReader();
      reader.readAsDataURL(blob);
      data = await new Promise<string>((resolve) => {
        reader.onloadend = () => resolve(reader.result as string);
      });
    }
  }

  let sizing;
  if (object.style.sizing?.fit) {
    const imageWidth =
      object.style.sizing.imageWidth ??
      (typeof w === "number" ? w : parseInt(w, 10));
    const imageHeight =
      object.style.sizing.imageHeight ??
      (typeof h === "number" ? h : parseInt(h, 10));

    if (isNaN(imageWidth) || isNaN(imageHeight)) {
      throw new TypeError(
        "When using sizing.fit, width and height must be numeric."
      );
    }

    sizing = {
      type: object.style.sizing.fit as "contain" | "cover" | "crop",
      w: imageWidth,
      h: imageHeight,
    };
  }

  return {
    data,
    sizing,
  };
};

const normalizeImageDataUri = (raw: string): string => {
  const withPrefix = raw.startsWith("data:") ? raw : `data:${raw}`;
  if (withPrefix.toLowerCase().includes("base64,")) {
    return withPrefix;
  }

  const commaIndex = withPrefix.indexOf(",");
  if (commaIndex < 0) {
    return withPrefix;
  }

  const header = withPrefix.slice(5, commaIndex);
  const payload = withPrefix.slice(commaIndex + 1);
  const decodedPayload = decodeURIComponent(payload);
  const base64Payload =
    typeof Buffer !== "undefined"
      ? Buffer.from(decodedPayload, "utf8").toString("base64")
      : btoa(unescape(encodeURIComponent(decodedPayload)));

  const normalizedHeader = header.replace(/;utf8$/i, "").replace(/;charset=utf-8$/i, "");
  return `data:${normalizedHeader};base64,${base64Payload}`;
};
