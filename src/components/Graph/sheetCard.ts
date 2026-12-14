import { createContext } from 'react';

/** Size of a sheet's opened card in flow units; it overflows the capsule's measured box. */
export const CARD_W = 236;
export const CARD_H = 150;

/** What a sheet capsule needs from the canvas to open its card and act on it. */
export interface SheetCardContextValue {
  /** The one selected node, which shows its card; null with no or several selected. */
  cardNodeId: string | null;
  focusNodeId: string | null;
  /** Focus on this sheet; while focused, focusing another one remembers the last for Back. */
  onFocus: (nodeId: string) => void;
  onClose: () => void;
}

export const SheetCardContext = createContext<SheetCardContextValue>({
  cardNodeId: null,
  focusNodeId: null,
  onFocus: () => {},
  onClose: () => {},
});
