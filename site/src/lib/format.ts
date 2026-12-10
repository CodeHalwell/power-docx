/** "1 page", "3 tables": counts for the showcase cards. */
export function plural(count: number, noun: string): string {
  return `${count} ${noun}${count === 1 ? "" : "s"}`;
}
