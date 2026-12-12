import { useState, useCallback, useEffect } from 'react';
import { FilePanel } from './components/FilePanel/FilePanel';
import { GraphView } from './components/Graph/GraphView';
import { TangleLogo } from './components/ui/TangleLogo';
import { saveFile, loadAllFiles, removeFile, clearAllFiles, type StoredFile } from './lib/storage';
import { parseWorkbookFromBuffer } from './lib/parser';
import { resolveImportedWorkbooks } from './components/FilePanel/importUtils';
import { C } from './components/Graph/constants';
import type { WorkbookFile } from './types';

export default function App() {
  const [workbooks, setWorkbooks] = useState<WorkbookFile[]>([]);
  const [highlightedFile, setHighlightedFile] = useState<string | null>(null);
  const [hiddenFiles, setHiddenFiles] = useState<Set<string>>(new Set());
  const [restoredCount, setRestoredCount] = useState(0);
  const [storageError, setStorageError] = useState<string | null>(null);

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
            restored.push(parseWorkbookFromBuffer(sf.data, sf.name, sf.id));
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

  const handleAddWorkbooks = useCallback((added: { workbook: WorkbookFile; data: ArrayBuffer }[]) => {
    setWorkbooks((prev) => [...prev, ...resolveImportedWorkbooks(prev, added.map((a) => a.workbook)).workbooks]);
    for (const { workbook, data } of added) {
      saveFile(workbook.id, workbook.originalName, data).catch(() =>
        setStorageError(`Could not save ${workbook.originalName} for next time. It stays open for now.`));
    }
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

  return (
    <div className="app-shell flex h-screen overflow-hidden" style={{ background: C.bg }}>
      {/* Sidebar */}
      <div
        className="app-sidebar w-72 shrink-0 flex h-full min-h-0 flex-col"
        style={{ background: C.bgPanel, borderRight: `1px solid ${C.border}` }}
      >
        {/* Header */}
        <div
          className="px-5 py-4"
          style={{ borderBottom: `1px solid ${C.border}` }}
        >
          <TangleLogo size={28} showText={true} />
        </div>

        <div className="flex-1 overflow-hidden">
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
      </div>

      {/* Graph canvas */}
      <div className="app-main flex-1 min-w-0 flex flex-col">
        <GraphView
          workbooks={workbooks}
          highlightedFile={highlightedFile}
          onHighlightClear={() => setHighlightedFile(null)}
          hiddenFiles={hiddenFiles}
          onToggleHidden={handleToggleHidden}
        />
      </div>
    </div>
  );
}
