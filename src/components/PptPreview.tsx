import React from "react";
import { PresentationProps } from "../core/nodes";
import { usePresentationDsl } from "../hooks/usePresentationDsl";
import Preview, { PreviewProps } from "./Preview";

export type PPTPreviewProps = {
  dsl: string;
  scope?: Record<string, unknown>;
  fallback?: React.ReactNode;
  renderError?: (error: Error) => React.ReactNode;
  onResolved?: (element: React.ReactElement<PresentationProps> | null) => void;
} & Omit<PreviewProps, "children">;

export const PPTPreview = ({
  dsl,
  scope,
  fallback,
  renderError,
  onResolved,
  ...previewProps
}: PPTPreviewProps) => {
  const { element, error, isPending } = usePresentationDsl(dsl, scope);

  React.useEffect(() => {
    onResolved?.(element);
  }, [element, onResolved]);

  if (error) {
    return (
      <>
        {renderError
          ? renderError(error)
          : (
              <div style={{ color: "#991B1B" }}>
                DSL error: {error.message}
              </div>
            )}
      </>
    );
  }

  if (!element) {
    return <>{isPending ? fallback ?? null : fallback ?? null}</>;
  }

  return <Preview {...previewProps}>{element}</Preview>;
};
