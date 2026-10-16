"use strict";

const MICROSOFT_CONNECTORS = {
  onedrive: {
    displayName: "OneDrive",
    providerName: "Microsoft",
    scope:
      "offline_access openid profile Files.Read Files.Read.All Files.ReadWrite Files.ReadWrite.All",
  },
  outlook: {
    displayName: "Outlook",
    providerName: "Microsoft",
    scope:
      "offline_access openid profile Mail.Read Mail.Send Calendars.Read Calendars.ReadWrite",
  },
  sharepoint: {
    displayName: "SharePoint",
    providerName: "Microsoft",
    scope: "offline_access openid profile Sites.Read.All Files.Read.All",
  },
  teams: {
    displayName: "Teams",
    providerName: "Microsoft",
    scope:
      "offline_access openid profile Chat.Read ChatMember.Read User.ReadBasic.All ChannelMessage.Read.All",
  },
};

function trimTrailingSlash(value) {
  return String(value || "").replace(/\/+$/, "");
}

function getAppBaseUrl() {
  return trimTrailingSlash(process.env.App_BASE_URL || "http://localhost:3080");
}

function buildMicrosoftLoginUrl(connectorKey) {
  const config = MICROSOFT_CONNECTORS[connectorKey];
  const tenantId = process.env.MICROSOFT_TENANT_ID;
  const clientId = process.env.MICROSOFT_CLIENT_ID;

  if (!config || !tenantId || !clientId) {
    return null;
  }

  const redirectUri = `${getAppBaseUrl()}/api/mcp/${connectorKey}/oauth/callback`;
  const url = new URL(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/authorize`);
  url.searchParams.set("client_id", clientId);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", redirectUri);
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", config.scope);
  return url.toString();
}

function extractProviderMessage(err) {
  return (
    err?.providerMessage ||
    err?.response?.data?.error?.message ||
    err?.response?.data?.error_description ||
    err?.response?.data?.message ||
    err?.response?.data?.title ||
    err?.message ||
    "The provider returned an unexpected error."
  );
}

function extractProviderCode(err) {
  return (
    err?.providerCode ||
    err?.response?.data?.error?.code ||
    err?.response?.data?.code ||
    null
  );
}

function compactErrorData(data) {
  return Object.fromEntries(
    Object.entries(data).filter(([, value]) => value !== undefined && value !== null && value !== "")
  );
}

function createJsonRpcError({ id, code, message, data }) {
  const error = { code, message };
  if (data && Object.keys(data).length > 0) {
    error.data = data;
  }

  return {
    jsonrpc: "2.0",
    id,
    error,
  };
}

function createAuthRequiredError({ id, connectorKey, displayName, providerName, loginUrl, nextSteps }) {
  return createJsonRpcError({
    id,
    code: 401,
    message: `Authentication required. Reconnect ${displayName} in App and sign in again.`,
    data: compactErrorData({
      category: "auth_required",
      connector: connectorKey,
      provider: providerName,
      loginUrl,
      nextSteps,
    }),
  });
}

function createToolExecutionError({
  id,
  toolName,
  err,
  connectorKey,
  displayName,
  providerName,
  loginUrl,
  authHelp,
}) {
  const status = err?.status || err?.response?.status || null;
  const providerMessage = extractProviderMessage(err);
  const providerCode = extractProviderCode(err);
  const isTimeout =
    err?.code === "ECONNABORTED" ||
    err?.code === "ETIMEDOUT" ||
    /timeout/i.test(providerMessage);
  const isNetwork =
    err?.code === "ENOTFOUND" ||
    err?.code === "ECONNREFUSED" ||
    err?.code === "ECONNRESET" ||
    err?.code === "EAI_AGAIN";

  let message = `Something went wrong while working with ${displayName}. Please try again.`;
  let category = "tool_error";
  let nextSteps = [];

  if (status === 401 || status === 403) {
    category = "auth_expired";
    message = `${displayName} rejected the current sign-in. Reconnect ${displayName} in App and approve the required access again.`;
    nextSteps = authHelp || [
      `Open App and reconnect the ${displayName} connector.`,
      `Sign in to ${providerName} again and approve the requested permissions.`,
    ];
  } else if (status === 404) {
    category = "not_found";
    message = `${displayName} could not find the requested resource. Verify the item ID, path, or search terms and try again.`;
    nextSteps = [
      "Double-check the item identifier or name you provided.",
      "Try a broader list or search command first to confirm the target exists.",
    ];
  } else if (status === 429) {
    category = "rate_limited";
    message = `${displayName} is rate limiting requests right now. Wait a moment and retry.`;
    nextSteps = ["Retry after a short delay.", "Reduce repeated requests if the issue continues."];
  } else if (isTimeout || isNetwork) {
    category = "network_error";
    message = `Unable to reach ${displayName} right now. Check connectivity or provider availability and try again.`;
    nextSteps = ["Retry in a moment.", `If the issue persists, verify ${providerName} service availability.`];
  } else if (status >= 400 && status < 500) {
    category = "request_error";
    message = `The request could not be completed in ${displayName}. Please confirm the item still exists and try again.`;
    nextSteps = [
      "Check the chat, channel, or message identifier and try again.",
      "If needed, list chats or messages first to find the correct item.",
    ];
  } else if (status >= 500) {
    category = "provider_error";
    message = `${displayName} is having trouble completing the request right now. Please try again shortly.`;
    nextSteps = ["Retry in a moment.", `If this keeps happening, check ${providerName} service health.`];
  }

  return createJsonRpcError({
    id,
    code: -32000,
    message,
    data: compactErrorData({
      category,
      connector: connectorKey,
      provider: providerName,
      tool: toolName,
      status,
      providerCode,
      loginUrl,
      nextSteps,
    }),
  });
}

module.exports = {
  buildMicrosoftLoginUrl,
  createAuthRequiredError,
  createToolExecutionError,
  createJsonRpcError,
};
