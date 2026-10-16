require("dotenv").config();
const express = require("express");
const {
  buildMicrosoftLoginUrl,
  createAuthRequiredError,
  createJsonRpcError,
  createToolExecutionError,
} = require("./mcp-error-utils");

const messages = require("./tools/messages");

const app = express();
app.use(express.json());

const { PORT = 8080 } = process.env;
const loginUrl = buildMicrosoftLoginUrl("teams");

function getBearerToken(req) {
  const auth = req.headers["authorization"] || "";
  return auth.startsWith("Bearer ") ? auth.slice(7) : null;
}

function maskToken(token) {
  if (!token) {
    return "none";
  }

  if (token.length <= 12) {
    return "***";
  }

  return `${token.slice(0, 6)}...${token.slice(-4)}`;
}

function createRequestId() {
  return `req-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

const allTools = [...messages.tools];

const handlers = {
  ...messages.handlers,
};

app.post("/mcp", async (req, res) => {
  const { id, method, params } = req.body || {};
  const requestId = createRequestId();

  console.log(`[${requestId}] method=${method || "unknown"} id=${id ?? "none"}`);

  if (method === "initialize") {
    return res.json({
      jsonrpc: "2.0",
      id,
      result: {
        protocolVersion: "2024-11-05",
        capabilities: { tools: {} },
        serverInfo: { name: "teams-mcp", version: "1.0.0" },
      },
    });
  }

  if (method === "tools/list") {
    return res.json({
      jsonrpc: "2.0",
      id,
      result: { tools: allTools },
    });
  }

  const accessToken = getBearerToken(req);
  console.log(`[${requestId}] token=${maskToken(accessToken)}`);

  if (!accessToken) {
    console.log(`[${requestId}] auth-missing`);
    return res.status(401).json(
      createAuthRequiredError({
        id,
        connectorKey: "teams",
        displayName: "Teams",
        providerName: "Microsoft",
        loginUrl,
        nextSteps: [
          "Reconnect the Teams connector in App.",
          "Sign in with Microsoft again and approve the required Teams read scopes.",
          loginUrl ? `If needed, start sign-in here: ${loginUrl}` : null,
        ].filter(Boolean),
      })
    );
  }

  if (method === "tools/call") {
    const toolName = params?.name;
    const handler = handlers[toolName];
    const args = params?.arguments || {};

    console.log(`[${requestId}] tool=${toolName || "unknown"} args=${JSON.stringify(args)}`);

    if (!handler) {
      console.log(`[${requestId}] tool-not-found=${toolName}`);
      return res.json(
        createJsonRpcError({
          id,
          code: -32601,
          message: "That Teams action is not available.",
          data: {
            category: "unsupported_tool",
            tool: toolName || null,
          },
        })
      );
    }

    try {
      const result = await handler({
        accessToken,
        params: args,
      });

      console.log(`[${requestId}] tool-success=${toolName}`);

      return res.json({
        jsonrpc: "2.0",
        id,
        result,
      });
    } catch (err) {
      const status = err?.response?.status;
      const graphError = err?.response?.data;
      const graphMessage = graphError?.error?.message || err?.message || "Unknown error";
      const message = status === 401 || status === 403
        ? "Teams needs you to sign in again before this request can continue."
        : "The Teams request could not be completed.";

      console.log(
        `[${requestId}] tool-failure=${toolName} status=${status || "none"} graphMessage=${graphMessage}`
      );
      if (graphError) {
        console.log(`[${requestId}] graph-error=${JSON.stringify(graphError)}`);
      }

      const errorForClient = new Error(message);
      errorForClient.response = err?.response;

      return res.json(
        createToolExecutionError({
          id,
          toolName,
          err: errorForClient,
          connectorKey: "teams",
          displayName: "Teams",
          providerName: "Microsoft",
          loginUrl,
          authHelp: [
            "Reconnect the Teams connector in App.",
            "Sign in with Microsoft again and approve the required Teams read scopes.",
            loginUrl ? `If needed, open this sign-in URL: ${loginUrl}` : null,
          ].filter(Boolean),
        })
      );
    }
  }

  return res.json({
    jsonrpc: "2.0",
    id,
    error: {
      code: -32601,
      message: "This request is not supported by the Teams MCP server.",
    },
  });
});

app.listen(PORT, () => {
  console.log(`Teams MCP running on http://localhost:${PORT}`);
});
