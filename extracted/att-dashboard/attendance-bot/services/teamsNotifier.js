const DEFAULT_TL_TEMPLATE = `Hi {{tl}},

Here is the attendance summary for your team ({{reportDate}}):
Total exceptions requiring attention: {{count}}

{{findingsList}}

Please review and confirm approval/action in WFM.`;

const DEFAULT_MANAGER_TEMPLATE = `Attendance Alert ({{reportDate}})
Agent: {{agentName}} ({{lob}})
Team Leader: {{tl}}
Issue: {{issue}} | Diff: {{diff}}
Actual: {{actual}} | Scheduled: {{scheduled}}
Approval: {{approvalStatus}}
Action: {{action}}`;

function renderTemplate(template, vars = {}) {
  const source = String(template || '');
  return source.replace(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g, (_, key) => {
    const val = vars[key];
    return val === undefined || val === null ? '' : String(val);
  });
}

function formatFindingsBulletList(findings = []) {
  return findings
    .map((f, idx) => {
      const diff = f.diffDisplay ? ` (${f.diffDisplay})` : '';
      const approval = f.approvalStatus ? ` [Approval: ${f.approvalStatus}]` : '';
      return `${idx + 1}. ${f.agentName} — ${f.issue}${diff}${approval}\n   Action: ${f.action}`;
    })
    .join('\n');
}

async function sendViaWebhook(webhookUrl, title, text) {
  if (!webhookUrl || !/^https?:\/\//i.test(webhookUrl)) {
    throw new Error('Invalid Microsoft Teams Webhook URL.');
  }

  // Supports both classic O365 Incoming Webhooks and Power Automate Workflows
  const payload = {
    type: 'message',
    attachments: [
      {
        contentType: 'application/vnd.microsoft.card.adaptive',
        contentUrl: null,
        content: {
          $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
          type: 'AdaptiveCard',
          version: '1.4',
          body: [
            {
              type: 'TextBlock',
              text: title || 'Attendance Notification',
              weight: 'Bolder',
              size: 'Medium',
              wrap: true
            },
            {
              type: 'TextBlock',
              text,
              wrap: true
            }
          ]
        }
      }
    ],
    text: `${title ? `**${title}**\n\n` : ''}${text}`
  };

  const response = await fetch(webhookUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });

  if (!response.ok) {
    const body = await response.text().catch(() => '');
    throw new Error(`Teams webhook failed (${response.status}): ${body || response.statusText}`);
  }

  return { delivered: true, channel: 'webhook' };
}

async function graphRequest(url, token, options = {}) {
  const response = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      ...(options.headers || {})
    }
  });

  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const msg = data?.error?.message || response.statusText || 'Microsoft Graph request failed';
    throw new Error(`Graph API (${response.status}): ${msg}`);
  }
  return data;
}

async function testTeamsConnection({ mode = 'graph', graphToken = '', webhookUrl = '' }) {
  if (mode === 'deeplink') {
    return {
      ok: true,
      mode: 'deeplink',
      account: 'My Teams App (Deep Link)'
    };
  }

  if (mode === 'webhook') {
    if (!webhookUrl || !/^https:\/\/.+/i.test(webhookUrl.trim())) {
      throw new Error('Please enter a valid HTTPS Teams Webhook / Workflow URL.');
    }
    return {
      ok: true,
      mode: 'webhook',
      account: 'Webhook / Power Automate URL configured'
    };
  }

  const token = String(graphToken || process.env.MS_GRAPH_TOKEN || '').trim();
  if (!token) {
    throw new Error('Microsoft Graph access token is required.');
  }

  const me = await graphRequest('https://graph.microsoft.com/v1.0/me', token);
  return {
    ok: true,
    mode: 'graph',
    account: me.displayName || me.userPrincipalName || me.mail || 'Connected',
    email: me.mail || me.userPrincipalName || ''
  };
}

async function sendDirectGraphMessage(graphToken, recipientEmail, messageText) {
  const token = String(graphToken || process.env.MS_GRAPH_TOKEN || '').trim();
  if (!token) {
    throw new Error('Microsoft Graph access token is required.');
  }
  if (!recipientEmail) {
    throw new Error('Recipient email or user principal name is required.');
  }

  const me = await graphRequest('https://graph.microsoft.com/v1.0/me', token);
  const targetUser = await graphRequest(
    `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(recipientEmail.trim())}`,
    token
  );

  const chat = await graphRequest('https://graph.microsoft.com/v1.0/chats', token, {
    method: 'POST',
    body: JSON.stringify({
      chatType: 'oneOnOne',
      members: [
        {
          '@odata.type': '#microsoft.graph.aadUserConversationMember',
          roles: ['owner'],
          'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${me.id}')`
        },
        {
          '@odata.type': '#microsoft.graph.aadUserConversationMember',
          roles: ['owner'],
          'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${targetUser.id}')`
        }
      ]
    })
  });

  const htmlBody = String(messageText || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\n/g, '<br>');

  await graphRequest(`https://graph.microsoft.com/v1.0/chats/${chat.id}/messages`, token, {
    method: 'POST',
    body: JSON.stringify({
      body: {
        contentType: 'html',
        content: htmlBody
      }
    })
  });

  return {
    delivered: true,
    channel: 'graph',
    recipient: targetUser.displayName || recipientEmail,
    chatId: chat.id
  };
}

async function dispatchTeamsMessage({ mode = 'graph', graphToken = '', webhookUrl = '', recipientEmail = '', title = '', message = '' }) {
  if (mode === 'webhook' || (webhookUrl && !recipientEmail)) {
    return sendViaWebhook(webhookUrl, title, message);
  }
  return sendDirectGraphMessage(graphToken, recipientEmail, title ? `${title}\n\n${message}` : message);
}

module.exports = {
  DEFAULT_TL_TEMPLATE,
  DEFAULT_MANAGER_TEMPLATE,
  renderTemplate,
  formatFindingsBulletList,
  testTeamsConnection,
  sendViaWebhook,
  sendDirectGraphMessage,
  dispatchTeamsMessage
};
