import { afterEach, describe, expect, it, vi } from "vitest";
import { checkGatewayConnection } from "../gateway/connection.js";

const config = { gatewayUrl: "http://127.0.0.1:5178", providerId: "chosen", model: "model-a", token: "local-test-token" };
const model = { id: "chosen", model: "model-a", enabled: true, isLocal: false, hasSecret: true };

function respond(status = 200, providers = [model]) {
  const fetch = vi.fn(async (url: string) => url.endsWith("/health")
    ? Response.json({ ok: true, providers: providers.length })
    : Response.json({ providers }, { status }));
  vi.stubGlobal("fetch", fetch);
  return fetch;
}

afterEach(() => vi.unstubAllGlobals());

describe("Word conversation readiness", () => {
  it("does not report a model ready just because the public health check passed", async () => {
    respond(503);
    expect(await checkGatewayConnection(config)).toEqual({ status: "unreachable" });
  });

  it("skips the authenticated list request when the token is missing", async () => {
    const fetch = respond();
    expect(await checkGatewayConnection({ ...config, token: "" })).toEqual({ status: "missingToken" });
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it("reports rejected credentials distinctly", async () => {
    respond(401);
    expect(await checkGatewayConnection(config)).toEqual({ status: "invalidToken" });
  });

  it("requires the exact enabled model selected in settings", async () => {
    respond(200, [{ ...model, enabled: false }]);
    expect(await checkGatewayConnection(config)).toEqual({ status: "missingModel" });
    respond();
    expect(await checkGatewayConnection({ ...config, model: "model-b" })).toEqual({ status: "wrongModel" });
    expect(await checkGatewayConnection(config)).toMatchObject({ status: "ready", provider: model });
  });

  it("distinguishes a missing upstream key from the local access token", async () => {
    respond(200, [{ ...model, hasSecret: false }]);
    expect(await checkGatewayConnection(config)).toEqual({ status: "missingKey" });
    respond(200, [{ ...model, hasSecret: false, isLocal: true }]);
    expect(await checkGatewayConnection(config)).toMatchObject({ status: "ready" });
  });
});
