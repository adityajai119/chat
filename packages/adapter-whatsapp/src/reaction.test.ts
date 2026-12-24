import { createHmac } from "node:crypto";
import { createMockChatInstance, createMockLogger } from "@chat-adapter/tests";
import { describe, expect, it } from "vitest";
import events from "../fixtures/events.json";
import { WhatsAppAdapter } from "./index";

function webhook(payload: unknown): Request {
  const body = JSON.stringify(payload);
  const signature = `sha256=${createHmac("sha256", "test-secret")
    .update(body)
    .digest("hex")}`;
  return new Request("https://example.com/webhook", {
    method: "POST",
    headers: {
      "x-hub-signature-256": signature,
      "content-type": "application/json",
    },
    body,
  });
}

function createTestAdapter(): WhatsAppAdapter {
  return new WhatsAppAdapter({
    accessToken: "test-token",
    appSecret: "test-secret",
    phoneNumberId: "123456789",
    verifyToken: "test-verify-token",
    userName: "test-bot",
    logger: createMockLogger(),
  });
}

describe("reaction webhook events", () => {
  it("reports a reaction removal without an emoji field as not added", async () => {
    const adapter = createTestAdapter();
    const chat = createMockChatInstance();
    await adapter.initialize(chat);
    const response = await adapter.handleWebhook(
      webhook(events.reactionRemoved)
    );
    expect(response.status).toBe(200);
    expect(chat.processReaction).toHaveBeenCalledWith(
      expect.objectContaining({
        added: false,
        rawEmoji: "",
        emoji: expect.objectContaining({ name: "" }),
        messageId: "wamid.original",
      }),
      undefined
    );
  });
});
