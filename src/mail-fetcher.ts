import "dotenv/config";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const AUTH_BASE_URL = "https://login.microsoftonline.com";
const DEFAULT_TENANT_ID = "common";
const DEFAULT_SCOPES = [
  "offline_access",
  "openid",
  "profile",
  "User.Read",
  "Mail.Read",
].join(" ");

type MicrosoftTokenSet = {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  scope: string;
  token_type: string;
  obtained_at: number;
};

type GraphMessage = {
  id: string;
  subject: string | null;
  from?: {
    emailAddress?: {
      address?: string;
      name?: string;
    };
  };
  receivedDateTime: string;
  isRead: boolean;
  bodyPreview: string;
};

type GraphListResponse = {
  value: GraphMessage[];
};

function getRequiredEnv(name: string): string {
  const value = process.env[name]?.trim();
  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
  return value;
}

function getTenantId(): string {
  return process.env.MICROSOFT_TENANT_ID?.trim() || DEFAULT_TENANT_ID;
}

function getRedirectUri(): string {
  return process.env.MICROSOFT_REDIRECT_URI?.trim() || "http://localhost:8787/callback";
}

function getTokenFilePath(): string {
  return process.env.MICROSOFT_TOKEN_PATH?.trim() || path.resolve(process.cwd(), ".data/ms-graph-tokens.json");
}

async function ensureTokenDirExists(tokenFilePath: string): Promise<void> {
  await mkdir(path.dirname(tokenFilePath), { recursive: true });
}

async function saveTokenSet(tokenSet: MicrosoftTokenSet): Promise<void> {
  const tokenFilePath = getTokenFilePath();
  await ensureTokenDirExists(tokenFilePath);
  await writeFile(tokenFilePath, JSON.stringify(tokenSet, null, 2), "utf8");
}

async function loadTokenSet(): Promise<MicrosoftTokenSet | null> {
  const tokenFilePath = getTokenFilePath();
  try {
    const raw = await readFile(tokenFilePath, "utf8");
    return JSON.parse(raw) as MicrosoftTokenSet;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") {
      return null;
    }
    throw error;
  }
}

function buildAuthorizeUrl(): string {
  const tenantId = getTenantId();
  const clientId = getRequiredEnv("MICROSOFT_CLIENT_ID");
  const redirectUri = getRedirectUri();
  const scopes = process.env.MICROSOFT_SCOPES?.trim() || DEFAULT_SCOPES;

  const params = new URLSearchParams({
    client_id: clientId,
    response_type: "code",
    redirect_uri: redirectUri,
    response_mode: "query",
    scope: scopes,
    prompt: "select_account",
  });

  return `${AUTH_BASE_URL}/${tenantId}/oauth2/v2.0/authorize?${params.toString()}`;
}

async function exchangeCodeForTokens(code: string): Promise<MicrosoftTokenSet> {
  const tenantId = getTenantId();
  const clientId = getRequiredEnv("MICROSOFT_CLIENT_ID");
  const clientSecret = getRequiredEnv("MICROSOFT_CLIENT_SECRET");
  const redirectUri = getRedirectUri();
  const scopes = process.env.MICROSOFT_SCOPES?.trim() || DEFAULT_SCOPES;

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "authorization_code",
    code,
    redirect_uri: redirectUri,
    scope: scopes,
  });

  const response = await fetch(`${AUTH_BASE_URL}/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
    },
    body,
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Microsoft token exchange failed (${response.status}): ${errorText}`);
  }

  const tokenResponse = (await response.json()) as Omit<MicrosoftTokenSet, "obtained_at">;
  return {
    ...tokenResponse,
    obtained_at: Date.now(),
  };
}

async function refreshAccessToken(refreshToken: string): Promise<MicrosoftTokenSet> {
  const tenantId = getTenantId();
  const clientId = getRequiredEnv("MICROSOFT_CLIENT_ID");
  const clientSecret = getRequiredEnv("MICROSOFT_CLIENT_SECRET");
  const scopes = process.env.MICROSOFT_SCOPES?.trim() || DEFAULT_SCOPES;

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "refresh_token",
    refresh_token: refreshToken,
    scope: scopes,
  });

  const response = await fetch(`${AUTH_BASE_URL}/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
    },
    body,
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Microsoft token refresh failed (${response.status}): ${errorText}`);
  }

  const tokenResponse = (await response.json()) as Omit<MicrosoftTokenSet, "obtained_at">;
  return {
    ...tokenResponse,
    refresh_token: tokenResponse.refresh_token || refreshToken,
    obtained_at: Date.now(),
  };
}

function isTokenExpired(tokenSet: MicrosoftTokenSet): boolean {
  const expiryBufferMs = 60_000;
  return Date.now() >= tokenSet.obtained_at + tokenSet.expires_in * 1000 - expiryBufferMs;
}

async function getValidAccessToken(): Promise<string> {
  const tokenSet = await loadTokenSet();
  if (!tokenSet) {
    throw new Error("No saved Microsoft tokens found. Run the auth flow first.");
  }

  if (!isTokenExpired(tokenSet)) {
    return tokenSet.access_token;
  }

  if (!tokenSet.refresh_token) {
    throw new Error("Saved token is expired and no refresh token is available.");
  }

  const refreshedTokenSet = await refreshAccessToken(tokenSet.refresh_token);
  await saveTokenSet(refreshedTokenSet);
  return refreshedTokenSet.access_token;
}

async function fetchInboxMessages(top = 10): Promise<GraphMessage[]> {
  const accessToken = await getValidAccessToken();

  const params = new URLSearchParams({
    $top: String(top),
    $select: "id,subject,from,receivedDateTime,isRead,bodyPreview",
    $orderby: "receivedDateTime desc",
  });

  const response = await fetch(`${GRAPH_BASE_URL}/me/messages?${params.toString()}`, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Microsoft Graph mail fetch failed (${response.status}): ${errorText}`);
  }

  const data = (await response.json()) as GraphListResponse;
  return data.value;
}

function printMessages(messages: GraphMessage[]): void {
  if (messages.length === 0) {
    console.log("No messages found.");
    return;
  }

  for (const [index, message] of messages.entries()) {
    const sender = message.from?.emailAddress?.address || "unknown";
    const senderName = message.from?.emailAddress?.name;
    const from = senderName ? `${senderName} <${sender}>` : sender;

    console.log(`${index + 1}. ${message.subject || "(no subject)"}`);
    console.log(`   From: ${from}`);
    console.log(`   Received: ${message.receivedDateTime}`);
    console.log(`   Read: ${message.isRead ? "yes" : "no"}`);
    console.log(`   Preview: ${message.bodyPreview.replace(/\s+/g, " ").trim()}`);
  }
}

async function runCli(): Promise<void> {
  const command = process.argv[2];

  switch (command) {
    case "auth-url": {
      console.log(buildAuthorizeUrl());
      return;
    }

    case "exchange": {
      const code = process.argv[3]?.trim();
      if (!code) {
        throw new Error("Missing authorization code. Usage: npm run graph:exchange -- \"<code>\"");
      }

      const tokenSet = await exchangeCodeForTokens(code);
      await saveTokenSet(tokenSet);
      console.log(`Tokens saved to ${getTokenFilePath()}`);
      return;
    }

    case "list": {
      const topArg = process.argv[3];
      const top = topArg ? Number(topArg) : 10;
      if (Number.isNaN(top) || top <= 0) {
        throw new Error("The message count must be a positive number.");
      }

      const messages = await fetchInboxMessages(top);
      printMessages(messages);
      return;
    }

    default: {
      console.log("Usage:");
      console.log("  npm run graph:auth-url");
      console.log("  npm run graph:exchange -- \"<authorization_code>\"");
      console.log("  npm run graph:list -- 10");
    }
  }
}

export {
  buildAuthorizeUrl,
  exchangeCodeForTokens,
  fetchInboxMessages,
  getValidAccessToken,
  refreshAccessToken,
};

if (require.main === module) {
  runCli().catch((error) => {
    console.error(error instanceof Error ? error.message : error);
    process.exitCode = 1;
  });
}
