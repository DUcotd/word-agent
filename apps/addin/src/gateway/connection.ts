import { GatewayClient, type GatewayProvider } from "./client.js";

export type ConnectionIssue = "offline" | "missingToken" | "invalidToken" | "unreachable" | "missingModel" | "wrongModel" | "missingKey";
export type GatewayConnection = { status: "ready"; provider: GatewayProvider } | { status: ConnectionIssue };

export async function checkGatewayConnection(
  config: { gatewayUrl: string; providerId: string; model: string; token: string },
  signal?: AbortSignal,
): Promise<GatewayConnection> {
  const token = config.token.trim();
  const client = new GatewayClient({ baseUrl: config.gatewayUrl, token });
  const health = await client.health(3000, signal);
  if (health?.ok !== true) return { status: "offline" };
  if (!token) return { status: "missingToken" };

  const result = await client.checkProviders(5000, signal);
  if (result.status === "unauthorized") return { status: "invalidToken" };
  if (result.status !== "ok") return { status: "unreachable" };
  const enabled = result.providers.filter((provider) => provider.enabled);
  if (enabled.length === 0) return { status: "missingModel" };

  const provider = enabled.find((item) => item.id === config.providerId && item.model === config.model);
  if (!provider) return { status: "wrongModel" };
  if (!provider.isLocal && provider.hasSecret === false) return { status: "missingKey" };
  return { status: "ready", provider };
}
