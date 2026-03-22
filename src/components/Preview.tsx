import React from "react";
import { PresentationProps } from "../core/nodes";
import {
  ComplexColor,
  HexColor,
  InternalImage,
  InternalMasterSlide,
  InternalShape,
  InternalSlide,
  InternalSlideObject,
  InternalTableCell,
  InternalTableStyle,
  InternalTextPart,
  InternalTextPartBaseStyle,
  normalizeJsx,
} from "../core/normalizer";
import { POINTS_TO_INCHES, layoutToInches } from "../core/util";

const normalizedColorToCSS = (color: HexColor | ComplexColor) => {
  if (typeof color === "string") {
    return color.startsWith("#") ? color : `#${color}`;
  }
  const r = parseInt(color.color.substring(0, 2), 16);
  const g = parseInt(color.color.substring(2, 4), 16);
  const b = parseInt(color.color.substring(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${1 - color.alpha / 100})`;
};

const normalizeBorderToCSS = (style: InternalTableStyle) =>
  `${style.borderWidth ?? 0}px solid ${
    style.borderColor
      ? normalizedColorToCSS(style.borderColor)
      : "transparent"
  }`;

const SlideObjectShape = ({
  shape,
  dimensions,
  slideWidth,
}: {
  shape: InternalShape;
  dimensions: [number, number];
  slideWidth: number;
}) => {
  const baseStyle: React.CSSProperties = {
    width: "100%",
    height: "100%",
    backgroundColor: shape.style.backgroundColor
      ? normalizedColorToCSS(shape.style.backgroundColor)
      : undefined,
  };

  if (shape.type === "rect") {
    return <div style={baseStyle} />;
  }
  if (shape.type === "ellipse") {
    return <div style={{ ...baseStyle, borderRadius: "100%" }} />;
  }
  return (
    <div
      style={{
        ...baseStyle,
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        overflow: "hidden",
      }}
    >
      <div
        style={{
          background:
            "repeating-linear-gradient(45deg, yellow, yellow 10px, black 10px, black 20px)",
          padding: 5,
          textAlign: "center",
        }}
      >
        <span style={{ backgroundColor: "white", padding: 2 }}>
          no preview for "{shape.type}"
        </span>
      </div>
    </div>
  );
};

interface ListParts {
  listType?: Exclude<InternalTextPart["bullet"], undefined | boolean>["type"];
  parts: InternalTextPart[];
}

const getTextStyleForPart = (
  style: Partial<InternalTextPartBaseStyle>,
  dimensions: [number, number],
  slideWidth: number
): React.CSSProperties => {
  const pointsToPx = (points: number) =>
    ((points * POINTS_TO_INCHES) / dimensions[0]) * slideWidth;

  let margin: string | undefined;
  if (style.margin !== undefined) {
    if (Array.isArray(style.margin)) {
      margin = style.margin.map((item) => `${pointsToPx(item)}px`).join(" ");
    } else {
      margin = `0 ${pointsToPx(style.margin)}px`;
    }
  }

  let verticalAlign: "start" | "center" | "end" | undefined;
  switch (style.verticalAlign) {
    case "top":
      verticalAlign = "start";
      break;
    case "middle":
      verticalAlign = "center";
      break;
    case "bottom":
      verticalAlign = "end";
      break;
  }

  const textDecorationParts: string[] = [];
  if (style.underline) {
    textDecorationParts.push("underline");
  }
  if (style.strike) {
    textDecorationParts.push("line-through");
  }

  return {
    fontSize: style.fontSize ? pointsToPx(style.fontSize) : undefined,
    color: style.color ? normalizedColorToCSS(style.color) : undefined,
    fontFamily: style.fontFace ?? undefined,
    fontWeight: style.bold ? "bold" : undefined,
    fontStyle: style.italic ? "italic" : undefined,
    padding: margin,
    lineHeight: style.lineSpacing
      ? `${pointsToPx(style.lineSpacing)}px`
      : undefined,
    letterSpacing: style.charSpacing
      ? `${pointsToPx(style.charSpacing)}px`
      : undefined,
    textDecoration: textDecorationParts.length
      ? textDecorationParts.join(" ")
      : undefined,
    marginTop: style.paraSpaceBefore
      ? `${pointsToPx(style.paraSpaceBefore)}px`
      : undefined,
    marginBottom: style.paraSpaceAfter
      ? `${pointsToPx(style.paraSpaceAfter)}px`
      : undefined,
    transform: style.rotate ? `rotate(${style.rotate}deg)` : undefined,
    alignItems: verticalAlign,
    backgroundColor: style.backgroundColor
      ? normalizedColorToCSS(style.backgroundColor)
      : undefined,
  };
};

const TextPreview = ({
  parts,
  dimensions,
  slideWidth,
  subscript,
  superscript,
}: {
  parts: InternalTextPart[];
  dimensions: [number, number];
  slideWidth: number;
  subscript: boolean | undefined;
  superscript: boolean | undefined;
}) => {
  const listsOfParts: ListParts[] = parts.reduce(
    (collectedSoFar: ListParts[], part) => {
      if (!part.bullet) {
        return [...collectedSoFar, { parts: [part] }];
      }
      const previousItem = collectedSoFar[collectedSoFar.length - 1];
      const bulletType = part.bullet === true ? "bullet" : part.bullet.type;
      if (previousItem && previousItem.listType === bulletType) {
        previousItem.parts.push(part);
        return collectedSoFar;
      }
      return [...collectedSoFar, { listType: bulletType, parts: [part] }];
    },
    []
  );

  let children = (
    <>
      {listsOfParts.reduce<React.ReactNode[]>((elements, { listType, parts }, index) => {
        if (!listType) {
          const nonListParts = parts.map((part, partIndex) => {
            const style = getTextStyleForPart(part.style, dimensions, slideWidth);
            if (part.link && "url" in part.link) {
              return (
                <a
                  key={`${index}-${partIndex}`}
                  title={part.link.tooltip}
                  href={part.link.url}
                  style={style}
                >
                  {part.text}
                </a>
              );
            }
            if (part.link && "slide" in part.link) {
              return (
                <a
                  key={`${index}-${partIndex}`}
                  title={part.link.tooltip}
                  style={{ ...style, cursor: "not-allowed" }}
                >
                  {part.text}
                </a>
              );
            }
            if (part.style.subscript) {
              return (
                <sub key={`${index}-${partIndex}`} style={style}>
                  {part.text}
                </sub>
              );
            }
            if (part.style.superscript) {
              return (
                <sup key={`${index}-${partIndex}`} style={style}>
                  {part.text}
                </sup>
              );
            }
            return (
              <span key={`${index}-${partIndex}`} style={style}>
                {part.text}
              </span>
            );
          });
          return [...elements, ...nonListParts];
        }

        const listParts = parts.map((part, partIndex) => {
          const style = getTextStyleForPart(part.style, dimensions, slideWidth);
          return (
            <li key={partIndex} style={style}>
              {part.text}
            </li>
          );
        });

        return [
          ...elements,
          listType === "number" ? (
            <ol key={index}>{listParts}</ol>
          ) : (
            <ul key={index}>{listParts}</ul>
          ),
        ];
      }, [])}
    </>
  );

  if (superscript) {
    children = <sup>{children}</sup>;
  } else if (subscript) {
    children = <sub>{children}</sub>;
  }

  return <div>{children}</div>;
};

const constrainObjectFit = (
  sizing: InternalImage["style"]["sizing"]
): "contain" | "cover" | undefined => {
  if (sizing?.fit === "contain" || sizing?.fit === "cover") {
    return sizing.fit;
  }
  return undefined;
};

const calculatePercentage = (value: number | string, total: number) =>
  typeof value === "number" ? (value / total) * 100 : parseInt(value, 10);

const SlideObjectPreview = ({
  object,
  dimensions,
  slideWidth,
  drawBoundingBoxes,
}: {
  object: InternalSlideObject;
  dimensions: [number, number];
  slideWidth: number;
  drawBoundingBoxes: boolean;
}) => {
  if (object.kind === "line") {
    const { x1, x2, y1, y2 } = object;
    const thickness = object.style.width ?? 1;
    const length = Math.sqrt((x2 - x1) ** 2 + (y2 - y1) ** 2);
    const centerX = (x1 + x2) / 2 - length / 2;
    const centerY = (y1 + y2) / 2;
    const angle = Math.atan2(y1 - y2, x1 - x2) * (180 / Math.PI);

    return (
      <div
        style={{
          position: "absolute",
          left: `${calculatePercentage(centerX, dimensions[0])}%`,
          top: `${calculatePercentage(centerY, dimensions[1])}%`,
          width: `${calculatePercentage(length, dimensions[0])}%`,
          transform: `rotate(${angle}deg) translateY(${thickness / 2}px)`,
          height: thickness,
          backgroundColor: object.style.color
            ? normalizedColorToCSS(object.style.color)
            : undefined,
        }}
      />
    );
  }

  const xPercentage = calculatePercentage(object.style.x, dimensions[0]);
  const yPercentage = calculatePercentage(object.style.y, dimensions[1]);
  const wPercentage = calculatePercentage(object.style.w, dimensions[0]);
  const hPercentage = calculatePercentage(object.style.h, dimensions[1]);

  return (
    <div
      style={{
        position: "absolute",
        left: `${xPercentage}%`,
        top: `${yPercentage}%`,
        width: `${wPercentage}%`,
        height: `${hPercentage}%`,
        outline: drawBoundingBoxes ? "1px solid red" : undefined,
        boxSizing: "border-box",
      }}
    >
      {object.kind === "text" ? (
        <div
          style={{
            ...getTextStyleForPart(object.style, dimensions, slideWidth),
            height: "100%",
            display: "flex",
            textAlign: object.style.align,
            justifyContent:
              object.style.align === "center"
                ? "center"
                : object.style.align === "right"
                  ? "flex-end"
                  : "flex-start",
          }}
        >
          <TextPreview
            parts={object.text}
            subscript={object.style.subscript}
            superscript={object.style.superscript}
            dimensions={dimensions}
            slideWidth={slideWidth}
          />
        </div>
      ) : object.kind === "image" ? (
        <img
          src={
            object.src.kind === "data" ? `data:${object.src.data}` : object.src.path
          }
          style={{
            width: "100%",
            height: "100%",
            objectFit: constrainObjectFit(object.style.sizing),
          }}
        />
      ) : object.kind === "table" ? (
        <table
          style={{
            width: "100%",
            height: "100%",
            border: normalizeBorderToCSS(object.style),
            borderCollapse: "collapse",
          }}
        >
          <tbody>
            {object.rows.map((row, i) => (
              <tr key={i}>
                {row.map((cell, j) => (
                  <td
                    key={`${i}-${j}`}
                    style={{
                      ...getTextStyleForPart(cell.style, dimensions, slideWidth),
                      border: normalizeBorderToCSS(object.style),
                      textAlign: cell.style.align,
                      verticalAlign: cell.style.verticalAlign,
                      padding: object.style.margin ?? undefined,
                    }}
                    colSpan={cell.colSpan}
                    rowSpan={cell.rowSpan}
                  >
                    <TextPreview
                      parts={cell.text}
                      subscript={cell.style.subscript}
                      superscript={cell.style.superscript}
                      dimensions={dimensions}
                      slideWidth={slideWidth}
                    />
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      ) : (
        <SlideObjectShape
          shape={object as InternalShape}
          dimensions={dimensions}
          slideWidth={slideWidth}
        />
      )}
    </div>
  );
};

const useResize = (targetRef: React.RefObject<HTMLDivElement | null>) => {
  const [width, setWidth] = React.useState(0);

  React.useEffect(() => {
    const handleResize = () => {
      if (!targetRef.current) {
        return;
      }
      setWidth(targetRef.current.offsetWidth);
    };

    handleResize();
    window.addEventListener("resize", handleResize);
    return () => window.removeEventListener("resize", handleResize);
  }, [targetRef]);

  return { width };
};

const SlidePreview = ({
  slide,
  masterSlide,
  dimensions,
  slideStyle,
  drawBoundingBoxes,
}: {
  slide: InternalSlide;
  masterSlide?: InternalMasterSlide;
  dimensions: [number, number];
  slideStyle?: React.CSSProperties;
  drawBoundingBoxes: boolean;
}) => {
  const ref = React.useRef<HTMLDivElement>(null);
  const { width } = useResize(ref);
  const backgroundColor = slide.backgroundColor ?? masterSlide?.backgroundColor;
  const backgroundImage = slide.backgroundImage ?? masterSlide?.backgroundImage;

  return (
    <div
      ref={ref}
      style={{
        width: "100%",
        height: width / (dimensions[0] / dimensions[1]),
        backgroundColor: backgroundColor
          ? normalizedColorToCSS(backgroundColor)
          : "white",
        backgroundImage: backgroundImage
          ? backgroundImage.kind === "path"
            ? `url("${backgroundImage.path}")`
            : `url("data:${backgroundImage.data}")`
          : undefined,
        backgroundSize: "contain",
        position: "relative",
        ...slideStyle,
      }}
    >
      {masterSlide?.objects.map((object, index) => (
        <SlideObjectPreview
          key={`master-${index}`}
          object={object}
          dimensions={dimensions}
          slideWidth={width}
          drawBoundingBoxes={drawBoundingBoxes}
        />
      ))}
      {slide.objects.map((object, index) => (
        <SlideObjectPreview
          key={`slide-${index}`}
          object={object}
          dimensions={dimensions}
          slideWidth={width}
          drawBoundingBoxes={drawBoundingBoxes}
        />
      ))}
    </div>
  );
};

export type PreviewProps = {
  children: React.ReactElement<PresentationProps>;
  slideStyle?: React.CSSProperties;
  drawBoundingBoxes?: boolean;
};

const Preview = ({
  children,
  slideStyle,
  drawBoundingBoxes = false,
}: PreviewProps): React.ReactElement | null => {
  if (!children) {
    return null;
  }

  const presentationNode = React.Children.only(children);
  try {
    const normalized = normalizeJsx(presentationNode);
    return (
      <div style={{ width: "100%", display: "grid", gap: 16 }}>
        {normalized.slides.map((slide, index) => (
          <SlidePreview
            key={index}
            slide={slide}
            masterSlide={
              (slide.masterName && normalized.masterSlides[slide.masterName]) ||
              undefined
            }
            dimensions={layoutToInches(normalized.layout)}
            slideStyle={slideStyle}
            drawBoundingBoxes={drawBoundingBoxes}
          />
        ))}
      </div>
    );
  } catch (error) {
    return (
      <div style={{ width: "100%", color: "orange" }}>
        invalid JSX: {error instanceof Error ? error.message : String(error)}
      </div>
    );
  }
};

export default Preview;
