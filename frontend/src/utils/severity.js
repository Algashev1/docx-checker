const SEVERITY_ORDER = { error: 3, warning: 2, info: 1 };

export function severityOfParagraph(paragraph, issuesById) {
  let worst = null;
  for (const id of paragraph.issue_ids) {
    const issue = issuesById[id];
    if (!issue) continue;
    if (!worst || SEVERITY_ORDER[issue.severity] > SEVERITY_ORDER[worst]) worst = issue.severity;
  }
  return worst;
}
