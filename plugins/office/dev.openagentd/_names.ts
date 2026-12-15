// Names, headings and sheet names come from files and from the agent's input, and a message goes back to the
// agent. A long one could carry text written as instructions, so messages show a few short items only.

// At most `max` characters of `text`, not ending inside a surrogate pair.
export function shown(text: string, max = 60): string {
  if (text.length <= max) return text;
  const end = /[\ud800-\udbff]/.test(text[max - 1]) ? max - 1 : max;
  return `${text.slice(0, end)}…`;
}

// The first 10 items, each cut by `format`, joined by commas, then "and N more" when there are others.
export function listed(items: Iterable<string>, format: (item: string) => string = shown): string {
  const all = [...items];
  const first = all.slice(0, 10).map(item => format(item)).join(", ");
  return all.length > 10 ? `${first} and ${all.length - 10} more` : first;
}
