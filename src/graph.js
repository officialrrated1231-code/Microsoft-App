// Microsoft Graph calls: unread Outlook mail and outstanding Teams (Education) assignments.
const GRAPH = 'https://graph.microsoft.com/v1.0';

async function graph(token, url, options = {}) {
  const res = await fetch(url.startsWith('http') ? url : GRAPH + url, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      ...(options.headers || {}),
    },
  });
  if (!res.ok) {
    const body = await res.text();
    const err = new Error(`Graph ${res.status}: ${body.slice(0, 300)}`);
    err.status = res.status;
    throw err;
  }
  return res.status === 204 ? null : res.json();
}

async function getMe(token) {
  return graph(token, '/me?$select=displayName,mail,userPrincipalName');
}

// Unread inbox messages, newest first. Once read (here or in Outlook) they drop out of this query.
async function getUnreadEmails(token, top = 30) {
  const params = new URLSearchParams({
    $filter: 'isRead eq false',
    $orderby: 'receivedDateTime desc',
    $top: String(top),
    $select: 'id,subject,from,receivedDateTime,bodyPreview,webLink,importance,hasAttachments',
  });
  const data = await graph(token, `/me/mailFolders/inbox/messages?${params}`);
  return data.value.map((m) => ({
    id: m.id,
    subject: m.subject || '(no subject)',
    from: m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown sender',
    fromAddress: m.from?.emailAddress?.address || '',
    received: m.receivedDateTime,
    preview: m.bodyPreview,
    webLink: m.webLink,
    important: m.importance === 'high',
    hasAttachments: m.hasAttachments,
  }));
}

async function markEmailRead(token, id) {
  await graph(token, `/me/messages/${encodeURIComponent(id)}`, {
    method: 'PATCH',
    body: JSON.stringify({ isRead: true }),
  });
}

// Submission states that count as "turned in" (or otherwise no longer on you).
const DONE_STATES = new Set(['submitted', 'returned', 'excused']);

// Assignments across all your Teams classes that are published and not yet turned in.
async function getOutstandingAssignments(token) {
  let url = '/education/me/assignments?$expand=submissions&$top=100';
  const all = [];
  while (url) {
    const data = await graph(token, url);
    all.push(...data.value);
    url = data['@odata.nextLink'];
  }

  const classNames = await getClassNames(token).catch(() => ({}));

  return all
    .filter((a) => a.status === 'assigned')
    .map((a) => {
      const sub = (a.submissions || [])[0];
      return {
        id: a.id,
        title: a.displayName,
        className: classNames[a.classId] || '',
        due: a.dueDateTime,
        assigned: a.assignedDateTime,
        webUrl: a.webUrl,
        submissionStatus: sub?.status || 'working',
      };
    })
    .filter((a) => !DONE_STATES.has(a.submissionStatus))
    .sort((x, y) => {
      // Soonest due first; no due date goes last; then most recently assigned.
      const dx = x.due ? Date.parse(x.due) : Infinity;
      const dy = y.due ? Date.parse(y.due) : Infinity;
      if (dx !== dy) return dx - dy;
      return Date.parse(y.assigned || 0) - Date.parse(x.assigned || 0);
    });
}

async function getClassNames(token) {
  const data = await graph(token, '/education/me/classes?$select=id,displayName');
  return Object.fromEntries(data.value.map((c) => [c.id, c.displayName]));
}

module.exports = { getMe, getUnreadEmails, markEmailRead, getOutstandingAssignments };
