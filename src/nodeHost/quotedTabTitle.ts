// A tab title as an A1 range names it: quoted, a quote inside doubled.
export function quotedTabTitle(title: string): string {
  return `'${title.replaceAll("'", "''")}'`;
}
