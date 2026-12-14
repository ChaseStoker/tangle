import { createContext } from 'react';

/** What a sheet capsule needs from the canvas to open its card and act on it. */
export interface SheetCardContextValue {
  /** The one selected node, which shows its card; null with no or several selected. */
  cardNodeId: string | null;
  focusNodeId: string | null;
  onFocus: (nodeId: string) => void;
  onExitFocus: () => void;
  onClose: () => void;
}

export const SheetCardContext = createContext<SheetCardContextValue>({
  cardNodeId: null,
  focusNodeId: null,
  onFocus: () => {},
  onExitFocus: () => {},
  onClose: () => {},
});
