/**
 * The warnings to show after a Text-mode render.
 *
 * Text mode renders again whenever the document's heading styles arrive or
 * change, so its own findings (tracked changes, mammoth's messages) are built
 * afresh each time rather than added to what the last render reported. Only
 * the warnings listed in `carried` — recorded earlier in the same render, such
 * as Visual mode failing over to Text — survive from `previous`. Each warning
 * appears once, in the order it was first reported.
 */
export function composeTextRenderWarnings(
  previous: readonly string[],
  fresh: readonly string[],
  carried: readonly string[],
): string[] {
  const keep = new Set(carried);
  return [...new Set([
    ...previous.filter((warning) => keep.has(warning)),
    ...fresh,
  ])];
}
