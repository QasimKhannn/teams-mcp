const axios = require("axios");

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

async function graphGet(accessToken, path) {
  const res = await axios.get(`${GRAPH_BASE}${path}`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });

  return res.data;
}

module.exports = {
  graphGet,
};
