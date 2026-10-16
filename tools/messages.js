const { graphGet } = require("../graph");

function parseTop(value, fallback) {
  const parsed = Number(value);
  if (!Number.isFinite(parsed)) {
    return fallback;
  }

  return Math.min(Math.max(Math.trunc(parsed), 1), 50);
}

function normalizeMember(member) {
  return {
    id: member.id || null,
    userId: member.userId || member.user?.id || null,
    displayName: member.displayName || member.user?.displayName || null,
    email: member.email || member.user?.email || null,
    tenantId: member.tenantId || null,
  };
}

function normalizeSenderIdentity(from) {
  return {
    id: from?.user?.id || from?.application?.id || null,
    displayName: from?.user?.displayName || from?.application?.displayName || null,
    email: from?.user?.userPrincipalName || null,
  };
}

function formatDateTime(value) {
  if (!value) {
    return "Unavailable";
  }

  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return "Unavailable";
  }

  return date.toLocaleString("en-US", {
    dateStyle: "medium",
    timeStyle: "short",
  });
}

function cleanText(value) {
  return String(value || "")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function formatParticipantList(participants) {
  if (!Array.isArray(participants) || participants.length === 0) {
    return "Participant details unavailable";
  }

  return participants
    .map((participant) => participant.displayName || participant.email || participant.userId || "Unknown participant")
    .join(", ");
}

function formatChatType(chatType) {
  if (chatType === "oneOnOne") {
    return "Direct message";
  }

  if (chatType === "group") {
    return "Group chat";
  }

  if (chatType === "meeting") {
    return "Meeting chat";
  }

  return chatType || "Chat";
}

function buildListSummary(title, items, emptyState) {
  if (!items.length) {
    return `${title}\n\n${emptyState}`;
  }

  return `${title}\n\n${items.join("\n\n")}`;
}

function formatChatCard(chat, index) {
  const heading = chat.counterpartDisplayName || chat.topic || `Chat ${index + 1}`;
  const details = [
    `${index + 1}. ${heading}`,
    `Type: ${formatChatType(chat.chatType)}`,
    `Participants: ${formatParticipantList(chat.participants)}`,
    `Last updated: ${formatDateTime(chat.lastUpdatedDateTime)}`,
  ];

  if (chat.topic && chat.topic !== heading) {
    details.splice(1, 0, `Topic: ${chat.topic}`);
  }

  if (chat.webUrl) {
    details.push(`Open in Teams: ${chat.webUrl}`);
  }

  if (chat.participantLookupStatus === "unavailable") {
    details.push("Note: Some participant details could not be loaded, so parts of this summary may be incomplete.");
  }

  return details.join("\n");
}

function formatMessageCard(message, index) {
  const preview = message.bodyPreview || message.summary || "No preview available";
  const details = [
    `${index + 1}. ${message.from || "Unknown sender"}`,
    `Sent: ${formatDateTime(message.createdDateTime)}`,
    `Preview: ${preview}`,
  ];

  if (message.subject) {
    details.push(`Subject: ${message.subject}`);
  }

  if (message.importance && message.importance !== "normal") {
    details.push(`Importance: ${message.importance}`);
  }

  if (message.webUrl) {
    details.push(`Open in Teams: ${message.webUrl}`);
  }

  return details.join("\n");
}

function createTextResult(text, structuredContent) {
  return {
    content: [
      {
        type: "text",
        text,
      },
    ],
    structuredContent,
  };
}

async function getCurrentUser(accessToken) {
  try {
    const me = await graphGet(accessToken, "/me?$select=id,displayName,mail,userPrincipalName");
    return {
      id: me.id || null,
      displayName: me.displayName || null,
      email: me.mail || me.userPrincipalName || null,
    };
  } catch {
    return null;
  }
}

async function getChatMembers(accessToken, chatId) {
  try {
    const encodedChatId = encodeURIComponent(chatId);
    const result = await graphGet(accessToken, `/chats/${encodedChatId}/members?$top=50`);
    return {
      members: (result.value || []).map(normalizeMember),
      lookupStatus: "success",
      lookupError: null,
    };
  } catch (err) {
    return {
      members: [],
      lookupStatus: "unavailable",
      lookupError: "Participant details could not be loaded for this chat.",
    };
  }
}

async function getCounterpartFromRecentMessages(accessToken, chatId, me) {
  try {
    const encodedChatId = encodeURIComponent(chatId);
    const result = await graphGet(accessToken, `/chats/${encodedChatId}/messages?$top=20`);
    const messages = result.value || [];

    for (const message of messages) {
      const sender = normalizeSenderIdentity(message.from);
      if (!sender.displayName && !sender.id && !sender.email) {
        continue;
      }

      const sameId = Boolean(me?.id && sender.id && me.id === sender.id);
      const sameName = Boolean(
        me?.displayName &&
        sender.displayName &&
        me.displayName.trim().toLowerCase() === sender.displayName.trim().toLowerCase()
      );
      const sameEmail = Boolean(
        me?.email &&
        sender.email &&
        me.email.trim().toLowerCase() === sender.email.trim().toLowerCase()
      );

      if (!sameId && !sameName && !sameEmail) {
        return {
          counterpart: {
            userId: sender.id,
            displayName: sender.displayName,
            email: sender.email,
          },
          source: "messages",
          error: null,
        };
      }
    }

    return {
      counterpart: null,
      source: "messages",
      error: "A matching participant could not be identified from recent messages.",
    };
  } catch (err) {
    return {
      counterpart: null,
      source: "messages",
      error: "Recent messages could not be used to identify the other participant.",
    };
  }
}

function mapChat(chat, details = {}) {
  const participants = details.participants || [];
  const counterpart = details.counterpart || null;

  return {
    id: chat.id,
    topic: chat.topic,
    chatType: chat.chatType,
    participantCount: participants.length,
    participants,
    counterpartDisplayName: counterpart?.displayName || null,
    counterpartEmail: counterpart?.email || null,
    counterpartSource: details.counterpartSource || null,
    participantLookupStatus: details.participantLookupStatus || "not-requested",
    participantLookupNote: details.participantLookupError || null,
    createdDateTime: chat.createdDateTime,
    lastUpdatedDateTime: chat.lastUpdatedDateTime,
    webUrl: chat.webUrl,
  };
}

function mapMessage(message) {
  return {
    id: message.id,
    createdDateTime: message.createdDateTime,
    lastModifiedDateTime: message.lastModifiedDateTime,
    deletedDateTime: message.deletedDateTime,
    from: message.from?.user?.displayName || message.from?.application?.displayName || null,
    subject: message.subject || null,
    summary: message.summary || null,
    bodyPreview: message.body?.content
      ? cleanText(message.body.content).slice(0, 300)
      : null,
    importance: message.importance || null,
    replyToId: message.replyToId || null,
    messageType: message.messageType || null,
    webUrl: message.webUrl || null,
  };
}

const tools = [
  {
    name: "list_teams_chats",
    description: "Show the user's recent Microsoft Teams chats with a friendly summary, including participant names when available.",
    inputSchema: {
      type: "object",
      properties: {
        top: {
          type: "number",
          minimum: 1,
          maximum: 50,
          description: "Maximum number of chats to return. Use a smaller number for a shorter summary.",
        },
      },
    },
  },
  {
    name: "list_chat_messages",
    description: "Show recent messages from a specific Teams chat in a readable, non-technical format.",
    inputSchema: {
      type: "object",
      properties: {
        chatId: {
          type: "string",
          description: "The Teams chat ID for the conversation to read.",
        },
        top: {
          type: "number",
          minimum: 1,
          maximum: 50,
          description: "Maximum number of recent messages to return.",
        },
      },
      required: ["chatId"],
    },
  },
  {
    name: "get_chat_message",
    description: "Show one specific message from a Teams chat with sender, time, and a readable preview.",
    inputSchema: {
      type: "object",
      properties: {
        chatId: {
          type: "string",
          description: "The Teams chat ID that contains the message.",
        },
        messageId: {
          type: "string",
          description: "The Teams message ID to retrieve.",
        },
      },
      required: ["chatId", "messageId"],
    },
  },
  {
    name: "list_channel_messages",
    description: "Show recent messages from a Teams channel in a readable, user-friendly format.",
    inputSchema: {
      type: "object",
      properties: {
        teamId: {
          type: "string",
          description: "The Microsoft Teams team ID.",
        },
        channelId: {
          type: "string",
          description: "The channel ID inside the team.",
        },
        top: {
          type: "number",
          minimum: 1,
          maximum: 50,
          description: "Maximum number of recent channel messages to return.",
        },
      },
      required: ["teamId", "channelId"],
    },
  },
  {
    name: "get_channel_message",
    description: "Show one specific Teams channel message with a readable summary instead of raw message data.",
    inputSchema: {
      type: "object",
      properties: {
        teamId: {
          type: "string",
          description: "The Microsoft Teams team ID.",
        },
        channelId: {
          type: "string",
          description: "The channel ID inside the team.",
        },
        messageId: {
          type: "string",
          description: "The Teams channel message ID to retrieve.",
        },
      },
      required: ["teamId", "channelId", "messageId"],
    },
  },
];

const handlers = {
  list_teams_chats: async ({ accessToken, params }) => {
    const top = parseTop(params.top, 10);

    const [result, me] = await Promise.all([
      graphGet(accessToken, `/me/chats?$top=${top}`),
      getCurrentUser(accessToken),
    ]);

    const chats = result.value || [];
    const enrichedChats = await Promise.all(
      chats.map(async (chat) => {
        const memberLookup = await getChatMembers(accessToken, chat.id);
        const participants = memberLookup.members;

        const participantsExcludingMe = me?.id
          ? participants.filter((participant) => participant.userId !== me.id)
          : participants;

        let counterpart = chat.chatType === "oneOnOne"
          ? (participantsExcludingMe[0] || participants[0] || null)
          : null;
        let counterpartSource = counterpart ? "members" : null;
        let counterpartFallbackError = null;

        if (chat.chatType === "oneOnOne" && !counterpart) {
          const fallback = await getCounterpartFromRecentMessages(accessToken, chat.id, me);
          counterpart = fallback.counterpart;
          counterpartSource = fallback.counterpart ? fallback.source : null;
          counterpartFallbackError = fallback.error;
        }

        return mapChat(chat, {
          participants,
          counterpart,
          counterpartSource,
          participantLookupStatus: memberLookup.lookupStatus,
          participantLookupError: memberLookup.lookupError || counterpartFallbackError,
        });
      })
    );

    const summary = buildListSummary(
      `Found ${enrichedChats.length} Teams ${enrichedChats.length === 1 ? "chat" : "chats"}.`,
      enrichedChats.map(formatChatCard),
      "No chats were found for this account."
    );

    return createTextResult(summary, {
      chatCount: enrichedChats.length,
      chats: enrichedChats,
    });
  },

  list_chat_messages: async ({ accessToken, params }) => {
    const top = parseTop(params.top, 20);
    const chatId = encodeURIComponent(params.chatId);

    const result = await graphGet(
      accessToken,
      `/chats/${chatId}/messages?$top=${top}`
    );

    const messages = (result.value || []).map(mapMessage);
    const summary = buildListSummary(
      `Showing ${messages.length} message${messages.length === 1 ? "" : "s"} from this chat.`,
      messages.map(formatMessageCard),
      "No messages were found in this chat."
    );

    return createTextResult(summary, {
      messageCount: messages.length,
      messages,
    });
  },

  get_chat_message: async ({ accessToken, params }) => {
    const chatId = encodeURIComponent(params.chatId);
    const messageId = encodeURIComponent(params.messageId);

    const message = await graphGet(
      accessToken,
      `/chats/${chatId}/messages/${messageId}`
    );

    const mappedMessage = mapMessage(message);
    const summary = `Here is the message you requested.\n\n${formatMessageCard(mappedMessage, 0)}`;

    return createTextResult(summary, {
      message: mappedMessage,
    });
  },

  list_channel_messages: async ({ accessToken, params }) => {
    const top = parseTop(params.top, 20);
    const teamId = encodeURIComponent(params.teamId);
    const channelId = encodeURIComponent(params.channelId);

    const result = await graphGet(
      accessToken,
      `/teams/${teamId}/channels/${channelId}/messages?$top=${top}`
    );

    const messages = (result.value || []).map(mapMessage);
    const summary = buildListSummary(
      `Showing ${messages.length} message${messages.length === 1 ? "" : "s"} from this channel.`,
      messages.map(formatMessageCard),
      "No messages were found in this channel."
    );

    return createTextResult(summary, {
      messageCount: messages.length,
      messages,
    });
  },

  get_channel_message: async ({ accessToken, params }) => {
    const teamId = encodeURIComponent(params.teamId);
    const channelId = encodeURIComponent(params.channelId);
    const messageId = encodeURIComponent(params.messageId);

    const message = await graphGet(
      accessToken,
      `/teams/${teamId}/channels/${channelId}/messages/${messageId}`
    );

    const mappedMessage = mapMessage(message);
    const summary = `Here is the channel message you requested.\n\n${formatMessageCard(mappedMessage, 0)}`;

    return createTextResult(summary, {
      message: mappedMessage,
    });
  },
};

module.exports = { tools, handlers };
