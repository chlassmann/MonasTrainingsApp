# AGENTS.md — Mona's Trainingsplan (Clasp/Web-App)

## Minify-Guard (siehe SR-2 in ~/.vibe/AGENTS.md)

Inline-JS in `Code-download/*.html` wird beim Minify zeilen-gejoint —
darum dort **nur Blockkommentare** `/* ... */`, nie `//`.

Vor jedem Commit/Push, der `Code-download/*.html` berührt:

    node ~/.vibe/tools/minify_guard.js Code-download          # Gate: Exit 1 bei Verstoß
    node ~/.vibe/tools/minify_guard.js Code-download --fix    # Auto-Fix: // -> /* */ in Inline-JS

Zusätzlich immer die üblichen Gates: `node --check` alle .js + Inline-JS-Extrakt parsen.
