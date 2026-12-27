type HistoryEntry = { taskId?: string; createdAt?: string; isDeleted?: boolean };

/** One list from the shared History and the user's own Microsoft 365 documents, which replace their shared entries in it. */
export function mergeHistory(shared: HistoryEntry[], own: HistoryEntry[]): HistoryEntry[] {
  const ids = new Set(own.map((task) => task.taskId));
  return [...shared.filter((task) => !ids.has(task.taskId)), ...own];
}
