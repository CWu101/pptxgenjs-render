import type PptxGenJs from "pptxgenjs";
import React from "react";
import {
  InternalImageSrc,
  InternalPresentation,
  InternalText,
  InternalTextPart,
  InternalTextPartBaseStyle,
} from "./normalizer";
import { ChildElement } from "./util";

export enum NodeTypes {
  SHAPE = "shape",
  LINE = "line",
  TEXT_LINK = "text-link",
  TEXT_BULLET = "text-bullet",
  SLIDE = "slide",
  MASTER_SLIDE = "master-slide",
  IMAGE = "image",
  TABLE_CELL = "table-cell",
  PRESENTATION = "presentation",
}

type VisualBaseProps = {
  style?: {
    x: number | string;
    y: number | string;
    w: number | string;
    h: number | string;
  };
};

interface TextNodeBaseStyle extends Omit<InternalTextPartBaseStyle, "color"> {
  color?: string;
}

type TextNodeBaseProps = Pick<InternalTextPart, "rtlMode" | "lang">;

export type TextLinkProps = TextNodeBaseProps & {
  children: string;
  tooltip?: string;
  style?: TextNodeBaseStyle;
} & ({ url: string } | { slide: number });

const TextLink: React.FC<TextLinkProps> =
  NodeTypes.TEXT_LINK as unknown as React.FC<TextLinkProps>;

export const isTextLink = (
  el: React.ReactElement
): el is React.ReactElement<TextLinkProps> => el.type === NodeTypes.TEXT_LINK;

export type TextBulletProps = TextNodeBaseProps & {
  children: TextChild;
  style?: TextNodeBaseStyle;
} & Omit<
    Exclude<PptxGenJs.TextBaseProps["bullet"], boolean | undefined>,
    "style"
  >;

const TextBullet: React.FC<TextBulletProps> =
  NodeTypes.TEXT_BULLET as unknown as React.FC<TextBulletProps>;

export const isTextBullet = (
  el: React.ReactElement
): el is React.ReactElement<TextBulletProps> =>
  el.type === NodeTypes.TEXT_BULLET;

export type TextChild =
  | string
  | number
  | ChildElement<TextLinkProps>
  | ChildElement<TextBulletProps>
  | TextChild[];

export type TextProps = TextNodeBaseProps & {
  children?: TextChild;
  style?: Partial<Exclude<VisualBaseProps["style"], undefined>> &
    TextNodeBaseStyle & {
      align?: InternalText["style"]["align"];
      verticalAlign?: InternalText["style"]["verticalAlign"];
    };
};

function TextFn(): null {
  return null;
}
(TextFn.prototype as any).isPptxTextElement = true;
(TextFn.prototype as any).Link = TextLink;
(TextFn.prototype as any).Bullet = TextBullet;

export const Text = Object.assign(TextFn, {
  Link: TextLink,
  Bullet: TextBullet,
});

(Text.prototype as any).isPptxTextElement = true;

export const isText = (
  el: React.ReactElement
): el is React.FunctionComponentElement<TextProps> =>
  el.type instanceof Function && el.type.prototype?.isPptxTextElement;

export type ImageProps = VisualBaseProps & {
  src: InternalImageSrc;
  style?: {
    backgroundSize?: "contain" | "cover";
    sizing?: {
      fit: "contain" | "cover" | "crop";
      imageWidth?: number;
      imageHeight?: number;
    };
  };
};

export const Image: React.FC<ImageProps> =
  NodeTypes.IMAGE as unknown as React.FC<ImageProps>;

export const isImage = (
  el: React.ReactElement
): el is React.ReactElement<ImageProps> => el.type === NodeTypes.IMAGE;

export type ShapeProps = VisualBaseProps & {
  type: keyof typeof PptxGenJs.ShapeType;
  children?: TextChild;
  style?: {
    backgroundColor?: string;
    borderWidth?: number;
    borderColor?: string;
  };
};

export const Shape: React.FC<ShapeProps> =
  NodeTypes.SHAPE as unknown as React.FC<ShapeProps>;

export const isShape = (
  el: React.ReactElement
): el is React.ReactElement<ShapeProps> => el.type === NodeTypes.SHAPE;

export type TableCellProps = TextProps & {
  colSpan?: number;
  rowSpan?: number;
};

export const TableCell: React.FC<TableCellProps> =
  NodeTypes.TABLE_CELL as unknown as React.FC<TableCellProps>;

export const isTableCell = (
  el: React.ReactElement
): el is React.ReactElement<TableCellProps> => el.type === NodeTypes.TABLE_CELL;

export type TableProps = VisualBaseProps & {
  rows: Array<Array<string | React.ReactElement<TableCellProps>>>;
  style?: {
    borderWidth?: number;
    borderColor?: string;
    width?: number;
    margin?: number;
  };
};

function TableFn(): null {
  return null;
}
(TableFn.prototype as any).isPptxTableElement = true;
(TableFn.prototype as any).Cell = TableCell;

export const Table = Object.assign(TableFn, {
  Cell: TableCell,
});

(Table.prototype as any).isPptxTableElement = true;

export const isTable = (
  el: React.ReactElement
): el is React.FunctionComponentElement<TableProps> =>
  el.type instanceof Function && el.type.prototype?.isPptxTableElement;

export type LineProps = {
  x1: number;
  x2: number;
  y1: number;
  y2: number;
  style?: {
    color?: string;
    width?: number;
  };
};

export const Line: React.FC<LineProps> =
  NodeTypes.LINE as unknown as React.FC<LineProps>;

export const isLine = (
  el: React.ReactElement
): el is React.ReactElement<LineProps> => el.type === NodeTypes.LINE;

export type VisualProps =
  | TextProps
  | ImageProps
  | ShapeProps
  | TableProps
  | TableCellProps
  | LineProps;

export type SlideProps = {
  children?: ChildElement<VisualProps>;
  masterName?: string;
  hidden?: boolean;
  style?: {
    backgroundColor?: string;
    backgroundImage?: InternalImageSrc;
  };
  notes?: string;
};

export const Slide: React.FC<SlideProps> =
  NodeTypes.SLIDE as unknown as React.FC<SlideProps>;

export type MasterSlideProps = {
  name: string;
  children?: ChildElement<VisualProps>;
  style?: {
    backgroundColor?: string;
    backgroundImage?: InternalImageSrc;
  };
};

export const MasterSlide: React.FC<MasterSlideProps> =
  NodeTypes.MASTER_SLIDE as unknown as React.FC<MasterSlideProps>;

export type PresentationProps = Omit<
  InternalPresentation,
  "slides" | "masterSlides" | "layout"
> & {
  children?: ChildElement<SlideProps | MasterSlideProps>;
  layout?: InternalPresentation["layout"];
};

export const Presentation: React.FC<PresentationProps> =
  NodeTypes.PRESENTATION as unknown as React.FC<PresentationProps>;

export const isReactPPTXComponent = (node: React.ReactElement): boolean =>
  Object.values(NodeTypes).includes(node.type as NodeTypes) ||
  isText(node) ||
  isTable(node);
