// User-safe copy for a failed connector call. The upstream message is never
// echoed: it can carry tenant and environment ids.
export function connectorErrorMessage(_error: unknown, connector: string): string {
  return `Couldn't load data from ${connector}. Try again.`;
}
