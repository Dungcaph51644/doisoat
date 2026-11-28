// Use the source location, not the contract number: suspected duplicates stay
// independent and can be reviewed/selected one row at a time.
export const contractRowId = (row) =>
  JSON.stringify([row.sourceSheet, row.sourceRow]);

export function selectedReconciliation(result, omitted, summarize, includeExcluded = false) {
  if (!result) return result;
  if (includeExcluded) {
    return summarize(
      [...result.included, ...result.excluded].filter((row) => !omitted.has(contractRowId(row))),
      result.start,
      result.end,
      result.excluded,
    );
  }
  if (!omitted.size) return result;
  return summarize(
    { records: result.included.filter((row) => !omitted.has(contractRowId(row))) },
    result.start,
    result.end,
  );
}
