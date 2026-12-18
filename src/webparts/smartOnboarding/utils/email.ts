/** Splits a typed list of email addresses (separated by ; , spaces or new lines) into unique addresses. */
export function parseEmails(text: string | undefined): string[] {
  const seen: Record<string, boolean> = {};
  return (text || '')
    .split(/[;,\s]+/)
    .map((s) => s.trim())
    .filter((s) => {
      const key = s.toLowerCase();
      if (!s || seen[key]) return false;
      seen[key] = true;
      return true;
    });
}

/** The addresses in a list that do not look like an email address. */
export function invalidEmails(text: string | undefined): string[] {
  return parseEmails(text).filter((s) => !/^[^\s@;,]+@[^\s@;,]+\.[^\s@;,]+$/.test(s));
}
