# F.L.E.X. PDF — Build Fix & Verification Helper

Because your project files (`src/App.jsx`, `src/pdfTools.js`, `src/flxvault.js`, `src/security.js`, `dist/`) live locally on your PC at:
`C:\Users\tadvi\Desktop\F.L.E.X\WEB\F.L.E.X. PDF`

this archive includes a ready-to-run PowerShell script (`fix-and-build.ps1`) that:
1. Backs up `src/App.jsx` before editing.
2. Removes any orphaned `}, [activeTool, files]);` line causing the esbuild `Unexpected ","` error.
3. Deduplicates `batchItems` / batch handlers and places them cleanly before `return (` in `App` to prevent TDZ `ReferenceError: Cannot access '...' before initialization`.
4. Runs `npm run build` to produce a clean `dist/` folder ready for upload.

## How to Run
1. Extract this ZIP into `C:\Users\tadvi\Desktop\F.L.E.X\WEB\F.L.E.X. PDF` (or run `fix-and-build.ps1` directly from inside that folder).
2. In PowerShell:
   ```powershell
   cd "C:\Users\tadvi\Desktop\F.L.E.X\WEB\F.L.E.X. PDF"
   powershell -ExecutionPolicy Bypass -File .\fix-and-build.ps1
   ```
3. Restart `npm run preview` and hard-refresh (`Ctrl + Shift + R`) at `http://127.0.0.1:4173/`.
