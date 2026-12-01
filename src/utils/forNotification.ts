const MAX_NOTIFICATION_NAME_LENGTH = 120;
// eslint-disable-next-line no-control-regex
const CONTROL_CHARS_RE = /[\u0000-\u001f\u007f-\u009f]+/g;

/**
 * Neutralizes a filename or label for VS Code notification messages so it
 * cannot be parsed as a clickable `[label](command:...)` link or inject
 * control characters.
 */
export function forNotification(name: string, maxLength = MAX_NOTIFICATION_NAME_LENGTH): string {
  const cleaned = name
    .replace(CONTROL_CHARS_RE, '')
    .replaceAll('[', '(')
    .replaceAll(']', ')');
  if (cleaned.length <= maxLength) {
    return cleaned;
  }
  if (maxLength <= 1) {
    return cleaned.slice(0, Math.max(0, maxLength));
  }
  return `${cleaned.slice(0, maxLength - 1)}…`;
}
