## Summary

<!-- Concise description of what changed and why. -->

## Linked Issue

<!-- e.g. Closes #123 or N/A -->

## Breaking Changes

<!-- List any breaking changes and migration notes, or write "None". -->

## Checklist

- [ ] `npm test` passes (`tsc --noEmit` and `node test/test.js`)
- [ ] `npm pack --dry-run` checked (published runtime file list is clean)
- [ ] Zero runtime dependencies preserved (`package.json` has no `dependencies`)
- [ ] `index.d.ts`, `types/consumer.ts`, and docs updated if public API changed
