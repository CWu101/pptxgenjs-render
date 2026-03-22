import React from "react";
import { PresentationProps } from "../core/nodes";
import { evaluateDsl } from "../runtime/evaluateDsl";

export type UsePresentationDslResult = {
  element: React.ReactElement<PresentationProps> | null;
  error: Error | null;
  isPending: boolean;
};

export const usePresentationDsl = (
  source: string,
  scope: Record<string, unknown> = {}
): UsePresentationDslResult => {
  const [element, setElement] =
    React.useState<React.ReactElement<PresentationProps> | null>(null);
  const [error, setError] = React.useState<Error | null>(null);
  const [isPending, setIsPending] = React.useState(false);

  React.useEffect(() => {
    let cancelled = false;
    setIsPending(true);

    React.startTransition(() => {
      try {
        const nextElement = evaluateDsl(source, scope);
        if (!cancelled) {
          setElement(nextElement);
          setError(null);
          setIsPending(false);
        }
      } catch (caughtError) {
        if (!cancelled) {
          setElement(null);
          setError(
            caughtError instanceof Error
              ? caughtError
              : new Error(String(caughtError))
          );
          setIsPending(false);
        }
      }
    });

    return () => {
      cancelled = true;
    };
  }, [source, scope]);

  return { element, error, isPending };
};
