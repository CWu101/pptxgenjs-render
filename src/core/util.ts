import React from "react";
import ReactIs from "react-is";
import { InternalPresentation } from "./normalizer";
import { isReactPPTXComponent } from "./nodes";

export const POINTS_TO_INCHES = 1 / 72;

export const layoutToInches = (
  layout: InternalPresentation["layout"]
): [number, number] => {
  switch (layout) {
    case "16x10":
      return [10, 6.25];
    case "16x9":
      return [10, 5.625];
    case "4x3":
      return [10, 7.5];
    case "wide":
      return [13.3, 7.5];
    default:
      return typeof layout === "object" && Object.keys(layout).length > 0
        ? [layout.width, layout.height]
        : [0, 0];
  }
};

export type ChildElement<P> = React.ReactElement<P> | ChildElement<P>[];

export function isReactElementOrElementArray<T>(
  arr: unknown
): arr is ChildElement<T> {
  return React.isValidElement(arr);
}

type PotentialChild = string | number | React.ReactElement;
type PotentialChildren = PotentialChild[];

export function flattenChildren(
  children: React.ReactNode,
  keys: (string | number)[] = []
): PotentialChildren {
  return React.Children.toArray(children).reduce(
    (acc: PotentialChildren, node, nodeIndex) => {
      if (ReactIs.isFragment(node)) {
        const fragmentNode = node as React.ReactElement<any>;
        acc.push(
          ...flattenChildren(
            fragmentNode.props.children,
            keys.concat(fragmentNode.key || nodeIndex)
          )
        );
      } else if (React.isValidElement(node)) {
        const elementNode = node as React.ReactElement<any>;
        if (isReactPPTXComponent(node)) {
          acc.push(
            React.cloneElement(elementNode, {
              key: keys.concat(String(elementNode.key)).join("."),
            })
          );
        } else {
          let nestedChildren = elementNode.props.children;
          if (elementNode.type instanceof Function) {
            nestedChildren = (elementNode.type as React.FunctionComponent<any>)(
              elementNode.props
            );
          }
          acc.push(
            ...flattenChildren(
              nestedChildren,
              keys.concat(elementNode.key || nodeIndex)
            )
          );
        }
      } else if (typeof node === "string" || typeof node === "number") {
        acc.push(node);
      }
      return acc;
    },
    []
  ) as PotentialChildren;
}
