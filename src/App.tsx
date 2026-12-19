import { useState, useCallback, useEffect, useRef } from 'react';
import { FilePanel, FILE_INPUT_ID } from './components/FilePanel/FilePanel';
import { GraphView } from './components/Graph/GraphView';
import { TangleLogo } from './components/ui/TangleLogo';
import { saveFile, loadAllFiles, removeFile, clearAllFiles, type StoredFile } from './lib/storage';
import { parseFileFromBuffer } from './lib/importFile';
import { planImport, resolveImportedWorkbooks, type ImportedFile, type ImportPlan } from './components/FilePanel/importUtils';
import { C } from './components/Graph/constants';
import type { WorkbookFile } from './types';

const SIDEBAR_KEY = 'tangle.sidebar';
const SIDEBAR_WIDTH = 252;

/** The sidebar starts closed, so the graph gets the whole window, and then remembers the user's choice. */
function readSidebarOpen(): boolean {
  try {
    return window.localStorage.getItem(SIDEBAR_KEY) === 'open';
  } catch {
    return false;
  }
}

/** Files dropped anywhere outside the sidebar go through the sidebar's file input, as if picked there. */
function forwardDroppedFiles(files: FileList) {
  const input = document.getElementById(FILE_INPUT_ID) as HTMLInputElement | null;
  if (!input || files.length === 0) return;
  const transfer = new DataTransfer();
  for (const file of Array.from(files)) transfer.items.add(file);
  input.files = transfer.files;
  input.dispatchEvent(new Event('change', { bubbles: true }));
}

function hasFiles(e: React.DragEvent): boolean {
  return Array.from(e.dataTransfer?.types ?? []).includes('Files');
}

export default function App() {
  const [workbooks, setWorkbooks] = useState<WorkbookFile[]>([]);
  // The loaded files as of the last change, ahead of the next render, so two
  // uploads that finish close together each plan against the other's result
  const workbooksRef = useRef<WorkbookFile[]>([]);
  useEffect(() => { workbooksRef.current = workbooks; }, [workbooks]);
  const [highlightedFile, setHighlightedFile] = useState<string | null>(null);
  const [hiddenFiles, setHiddenFiles] = useState<Set<string>>(new Set());
  const [restoredCount, setRestoredCount] = useState(0);
  const [storageError, setStorageError] = useState<string | null>(null);
  const [sidebarOpen, setSidebarOpen] = useState(readSidebarOpen);

  useEffect(() => {
    try {
      window.localStorage.setItem(SIDEBAR_KEY, sidebarOpen ? 'open' : 'closed');
    } catch {
      // localStorage blocked: the choice lasts for this visit only.
    }
  }, [sidebarOpen]);

  // Restore files from IndexedDB on mount. StrictMode runs this effect twice in
  // development: the first run is cancelled, and merging by id makes any
  // repeat harmless. Files uploaded while restoring are kept.
  useEffect(() => {
    let cancelled = false;
    loadAllFiles().then(
      (stored) => {
        if (cancelled) return;
        const restored: WorkbookFile[] = [];
        const failed: StoredFile[] = [];
        for (const sf of stored) {
          try {
            restored.push(parseFileFromBuffer(sf.data, sf.name, sf.id));
          } catch (err) {
            console.warn(`[tangle] could not restore ${sf.name}:`, err);
            failed.push(sf);
          }
        }
        if (restored.length > 0) {
          setWorkbooks((prev) => {
            const loaded = new Set(prev.map((wb) => wb.id));
            const fresh = restored.filter((wb) => !loaded.has(wb.id));
            return [...prev, ...resolveImportedWorkbooks(prev, fresh).workbooks];
          });
          setRestoredCount(restored.length);
        }
        if (failed.length > 0) {
          // An unreadable copy would fail again on every load; the original file is still on disk.
          for (const sf of failed) removeFile(sf.id).catch(() => {});
          setStorageError(`Could not restore ${failed.map((sf) => sf.name).join(', ')}. Upload ${failed.length === 1 ? 'it' : 'them'} again if needed.`);
        }
      },
      () => {
        if (!cancelled) setStorageError('Could not open saved files. Starting empty.');
      },
    );
    return () => { cancelled = true; };
  }, []);

  const handleAddWorkbooks = useCallback((files: ImportedFile[]): ImportPlan => {
    const plan = planImport(workbooksRef.current, files);
    const replaced = new Map(plan.replace.map(({ old, next }) => [old.id, next.workbook]));
    // A new version takes the old one's place and name, so hidden state and links carry over
    const kept = workbooksRef.current.map((wb) => {
      const next = replaced.get(wb.id);
      return next ? { ...next, name: wb.name } : wb;
    });
    const next = [...kept, ...resolveImportedWorkbooks(kept, plan.add.map((a) => a.workbook)).workbooks];
    workbooksRef.current = next;
    setWorkbooks(next);
    for (const { old } of plan.replace) removeFile(old.id).catch(() => {});
    for (const { workbook, data } of [...plan.add, ...plan.replace.map((r) => r.next)]) {
      saveFile(workbook.id, workbook.originalName, data).catch(() =>
        setStorageError(`Could not save ${workbook.originalName} for next time. It stays open for now.`));
    }
    return plan;
  }, []);

  const handleRemoveWorkbook = useCallback((removed: WorkbookFile) => {
    setWorkbooks((prev) => prev.filter((wb) => wb.id !== removed.id));
    setHiddenFiles((prev) => {
      if (!prev.has(removed.name)) return prev;
      const next = new Set(prev);
      next.delete(removed.name);
      return next;
    });
    removeFile(removed.id).catch(() =>
      setStorageError(`Could not remove ${removed.originalName} from saved files. It may come back next time.`));
  }, []);

  const handleClearAll = useCallback(() => {
    setWorkbooks([]);
    setHiddenFiles(new Set());
    clearAllFiles().catch(() =>
      setStorageError('Could not clear saved files. They may come back next time.'));
  }, []);

  const handleLocateFile = useCallback((workbookName: string) => {
    setHighlightedFile(workbookName);
  }, []);

  const handleToggleHidden = useCallback((workbookName: string) => {
    setHiddenFiles((prev) => {
      const next = new Set(prev);
      if (next.has(workbookName)) {
        next.delete(workbookName);
      } else {
        next.add(workbookName);
      }
      return next;
    });
  }, []);

  const sidebarLabel = sidebarOpen ? 'Hide workbooks' : 'Show workbooks';

  return (
    <div
      className="app-shell relative h-screen overflow-hidden"
      style={{ background: C.bg }}
      onDragOver={(e) => { if (hasFiles(e)) e.preventDefault(); }}
      onDrop={(e) => {
        // The sidebar's own drop zone handles its drops and marks them handled.
        if (e.defaultPrevented || !hasFiles(e)) return;
        e.preventDefault();
        forwardDroppedFiles(e.dataTransfer.files);
      }}
    >
      <div className="app-main absolute inset-0 flex flex-col">
        <GraphView
          workbooks={workbooks}
          highlightedFile={highlightedFile}
          onHighlightClear={() => setHighlightedFile(null)}
          hiddenFiles={hiddenFiles}
          onToggleHidden={handleToggleHidden}
          sidebarOpen={sidebarOpen}
        />
      </div>

      <aside
        className="app-sidebar tg-glass flex flex-col"
        aria-label="Workbooks"
        aria-hidden={!sidebarOpen}
        inert={!sidebarOpen}
        style={{
          position: 'absolute', left: 8, top: 8, bottom: 8, width: SIDEBAR_WIDTH,
          borderRadius: 20, overflow: 'hidden', zIndex: 30,
          transform: sidebarOpen ? 'none' : `translateX(-${SIDEBAR_WIDTH + 24}px)`,
          opacity: sidebarOpen ? 1 : 0,
          transition: 'transform 0.35s cubic-bezier(0.2,0.8,0.2,1), opacity 0.25s',
        }}
      >
        <div style={{ height: 52, flexShrink: 0 }} />
        <div className="flex-1 min-h-0 overflow-hidden">
          <FilePanel
            workbooks={workbooks}
            onAddWorkbooks={handleAddWorkbooks}
            onRemoveWorkbook={handleRemoveWorkbook}
            onLocateFile={handleLocateFile}
            hiddenFiles={hiddenFiles}
            onToggleHidden={handleToggleHidden}
            onClearAll={handleClearAll}
            restoredCount={restoredCount}
            onRestoredDismiss={() => setRestoredCount(0)}
            storageError={storageError}
            onStorageErrorDismiss={() => setStorageError(null)}
          />
        </div>
        <div className="flex items-center gap-2" style={{ padding: '10px 18px 14px', fontSize: 11, color: C.textMuted }}>
          <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2} aria-hidden="true">
            <rect x="5" y="11" width="14" height="10" rx="2" /><path d="M8 11V8a4 4 0 0 1 8 0v3" />
          </svg>
          Stays on this device
        </div>
      </aside>

      <div
        className="tg-glass flex items-center"
        style={{ position: 'absolute', left: 16, top: 14, height: 36, gap: 8, padding: '0 4px 0 12px', borderRadius: 18, zIndex: 31 }}
      >
        <TangleLogo size={22} showText={false} />
        <button
          type="button"
          data-testid="sidebar-toggle"
          onClick={() => setSidebarOpen((open) => !open)}
          aria-label={sidebarLabel}
          title={sidebarLabel}
          aria-expanded={sidebarOpen}
          style={{
            width: 34, height: 28, border: 0, borderRadius: 14, padding: 0, cursor: 'pointer',
            display: 'flex', alignItems: 'center', justifyContent: 'center',
            background: sidebarOpen ? C.surfaceHi : 'transparent',
            color: sidebarOpen ? C.accent : C.textPrimary,
          }}
        >
          <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.7} strokeLinejoin="round" aria-hidden="true">
            <rect x="3.5" y="5" width="17" height="14" rx="2.5" /><path d="M9.5 5v14" />
          </svg>
        </button>
      </div>
    </div>
  );
}
