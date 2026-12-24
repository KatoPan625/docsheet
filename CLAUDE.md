# DocSheet

Browser-only tool (Vite, React, TypeScript) that turns Word, PDF, scans and photos of Vietnamese court case lists into Excel. Files are never uploaded; OCR runs locally with tesseract.js.

## Commands

- `npm run dev`: dev server, port 5173
- `npx vitest run --dir src`: tests (`--dir src` keeps out copies in `.claude/worktrees/`)
- `npx tsc -b`: type check
- `npm run lint`: oxlint
- `npm run build`: production build

## Conventions

- The GitHub repository is public. `samples/` (except `samples/generated/`), `scripts/` and `src/test/` may hold real case files and are git-ignored: never commit them, and use made-up names and case numbers in tests.
- UI text is Vietnamese. Update `HUONG-DAN.md` with every visible change, and `public/privacy.html` when stored or exported data changes.
- Fixes for misread text are suggested, reviewed by the user, then applied with undo. Never change case data silently.
- An OCR cell has `conf` and `src`. Once the user edits it, `conf` is dropped: later suggestions must skip that cell.
- Judge names are stored apart from the report template, so that resetting the template does not erase them.
- The Content-Security-Policy is in `vercel.json` and the dev server does not send it: test new outside connections on a deployment.
- Windows ignores case in file names: do not add two modules that differ only by case.
