// Prevent a slow import from overwriting edits, a newer open request or a closed editor.
export function fileImportGate(readState: () => string, alive: () => boolean, changed: () => void) {
  let sequence = 0, closed = false;
  function invalidate() { sequence++; }
  function close() { closed = true; invalidate(); }
  function begin() {
    const id = ++sequence, before = readState();
    return () => {
      if (closed || id !== sequence || !alive()) return false;
      if (readState() === before) return true;
      invalidate();
      changed();
      return false;
    };
  }
  return { begin, invalidate, close };
}
