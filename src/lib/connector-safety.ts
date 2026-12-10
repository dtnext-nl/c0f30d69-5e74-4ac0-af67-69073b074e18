type DiagnosticBindingScope = "table" | "action";

export function diagnosticHttpStatus(value: unknown): number | undefined {
  if (typeof value !== "number" || !Number.isInteger(value)) return undefined;
  return value >= 100 && value <= 599 ? value : undefined;
}

export function logConnectorFailure(operation: string, bindingScope: DiagnosticBindingScope, error: unknown): void {
  const fields = typeof error === "object" && error !== null ? (error as Record<string, unknown>) : {};
  console.error("connector operation failed", { operation, bindingScope, status: diagnosticHttpStatus(fields.status) });
}

export function displayValue(value: unknown): string {
  if (value === null || value === undefined) return "Not set";
  if (typeof value === "string") return value.trim() || "Not set";
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  return "Unavailable";
}

export function optionalProtocolString(value: unknown, fieldName: string): string | undefined {
  if (value === null || value === undefined || value === "") return undefined;
  if (typeof value !== "string") throw new Error(`invalid ${fieldName}`);
  if (value.trim() === "") return undefined;
  return value;
}

export function escapeODataStringLiteral(value: string): string {
  return value.replaceAll("'", "''");
}
