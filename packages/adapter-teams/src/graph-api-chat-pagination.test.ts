import { createMockState } from "@chat-adapter/tests";
import type { Client as GraphClient } from "@microsoft/teams.graph";
import { chats, teams } from "@microsoft/teams.graph-endpoints";
import { Chat, ConsoleLogger } from "chat";
import { describe, expect, it, vi } from "vitest";
import type { TeamsApp } from "./app";
import { TeamsGraphReader } from "./graph-api";
import { createTeamsAdapter } from "./index";
import { TeamsFormatConverter } from "./markdown";
import { encodeThreadId } from "./thread-id";

const CHAT_MESSAGE_LT_FILTER_PATTERN = /^createdDateTime lt (.+)$/;

function createAttachmentFetchers() {
  return {
    createAnonymousFetchData: vi.fn(),
    fetchAuthenticated: vi.fn(),
    fetchGraphFile: vi.fn(),
    fetchGraphHostedContent: vi.fn(),
  };
}

describe("chat message pagination (Graph query limits)", () => {
  const conversationId = "19:group-chat@thread.v2";
  const groupChatThreadId = encodeThreadId({
    conversationId,
    conversationType: "groupChat",
    serviceUrl: "https://smba.trafficmanager.net/teams/",
  });

  function graphChatMessages(count = 60) {
    const all = Array.from({ length: count }, (_, index) => {
      const createdDateTime = new Date(
        Date.UTC(2026, 0, 1, 0, index)
      ).toISOString();
      return {
        id: String(Date.parse(createdDateTime)),
        createdDateTime,
        body: { contentType: "text", content: `message ${index + 1}` },
        from: {
          user: { id: `user-${index % 3}`, displayName: `User ${index % 3}` },
        },
      };
    });
    // Applies the query limits Microsoft Graph documents for
    // GET /chats/{id}/messages: $top at most 50, descending order only, and
    // createdDateTime lt filters only.
    const call = vi.fn(
      async (endpoint: unknown, params: Record<string, unknown>) => {
        if (endpoint !== chats.messages.list) {
          throw new Error("Unexpected Graph endpoint for chat messages");
        }
        const top = Number(params.$top ?? 20);
        const orderby = (params.$orderby as string[] | undefined) ?? [];
        const filter = (params.$filter as string | undefined) ?? "";
        if (top > 50) {
          throw new Error("The limit of '50' for Top query has been exceeded");
        }
        if (orderby.some((value) => value.endsWith(" asc"))) {
          throw new Error(
            "QueryOptions to order by 'CreatedDateTime' in 'Ascending' direction is not supported."
          );
        }
        const before = CHAT_MESSAGE_LT_FILTER_PATTERN.exec(filter)?.[1];
        if (filter && !before) {
          throw new Error(`Unsupported chat message filter: ${filter}`);
        }
        const value = all
          .filter((message) => !before || message.createdDateTime < before)
          .reverse()
          .slice(0, top);
        return { value };
      }
    );
    return { all, call };
  }

  function createReader(graph: Record<string, unknown>) {
    return new TeamsGraphReader({
      attachmentFetchers: createAttachmentFetchers(),
      botId: "test-app",
      graph: graph as unknown as GraphClient,
      formatConverter: new TeamsFormatConverter(),
      getGraphContext: async () => null,
      logger: new ConsoleLogger("error"),
    });
  }

  it("caps $top at 50 and returns every chat message oldest first", async () => {
    const { all, call } = graphChatMessages();
    const reader = createReader({ call });

    const result = await reader.fetchMessages(groupChatThreadId, {
      limit: 100,
    });

    expect(result.messages.map((message) => message.id)).toEqual(
      all.map((message) => message.id)
    );
    expect(result.nextCursor).toBeUndefined();
    const requests = call.mock.calls.map(
      ([, params]) => params as Record<string, unknown>
    );
    expect(requests.map((params) => params.$top)).toEqual([50, 50]);
    expect(requests.map((params) => params.$orderby)).toEqual([
      ["createdDateTime desc"],
      ["createdDateTime desc"],
    ]);
    expect(requests[1].$filter).toBe(
      `createdDateTime lt ${all[10].createdDateTime}`
    );
  });

  it("pages backward with createdDateTime lt cursors", async () => {
    const { all, call } = graphChatMessages();
    const reader = createReader({ call });

    const first = await reader.fetchMessages(groupChatThreadId, {
      limit: 50,
    });
    expect(first.messages.map((message) => message.id)).toEqual(
      all.slice(10).map((message) => message.id)
    );
    expect(first.nextCursor).toBe(all[10].createdDateTime);

    const second = await reader.fetchMessages(groupChatThreadId, {
      limit: 50,
      cursor: first.nextCursor,
    });
    expect(second.messages.map((message) => message.id)).toEqual(
      all.slice(0, 10).map((message) => message.id)
    );
    expect(second.nextCursor).toBeUndefined();
    expect(call).toHaveBeenLastCalledWith(chats.messages.list, {
      "chat-id": conversationId,
      $top: 50,
      $orderby: ["createdDateTime desc"],
      $filter: `createdDateTime lt ${all[10].createdDateTime}`,
    });
  });

  it("pages forward across Graph limits from the oldest message", async () => {
    const { all, call } = graphChatMessages();
    const reader = createReader({ call });

    const pages: string[][] = [];
    let cursor: string | undefined;
    do {
      const result = await reader.fetchMessages(groupChatThreadId, {
        direction: "forward",
        limit: 20,
        cursor,
      });
      pages.push(result.messages.map((message) => message.id));
      expect(pages.length).toBeLessThanOrEqual(3);
      cursor = result.nextCursor;
    } while (cursor);

    expect(pages).toEqual([
      all.slice(0, 20).map((message) => message.id),
      all.slice(20, 40).map((message) => message.id),
      all.slice(40).map((message) => message.id),
    ]);
    for (const [, params] of call.mock.calls) {
      const request = params as Record<string, unknown>;
      expect(Number(request.$top)).toBeLessThanOrEqual(50);
      expect(request.$orderby).toEqual(["createdDateTime desc"]);
      expect(String(request.$filter ?? "")).not.toContain(" gt ");
    }
  });

  it("follows Graph @odata.nextLink pages for chat messages", async () => {
    const { all } = graphChatMessages();
    const nextLink =
      "https://graph.microsoft.com/v1.0/chats/19:group-chat@thread.v2/messages?$skiptoken=page-2";
    const call = vi.fn(async () => ({
      value: [...all.slice(30)].reverse(),
      "@odata.nextLink": nextLink,
    }));
    const get = vi.fn(async () => ({
      data: { value: [...all.slice(0, 30)].reverse() },
    }));
    const reader = createReader({ call, http: { get } });

    const result = await reader.fetchMessages(groupChatThreadId, {
      direction: "forward",
      limit: 100,
    });

    expect(call).toHaveBeenCalledTimes(1);
    expect(get).toHaveBeenCalledExactlyOnceWith(nextLink);
    expect(result.messages.map((message) => message.id)).toEqual(
      all.map((message) => message.id)
    );
    expect(result.nextCursor).toBeUndefined();
  });

  it("yields all chat messages and participants through a Chat thread", async () => {
    const { all, call } = graphChatMessages();
    const adapter = createTeamsAdapter({
      appId: "bot-id",
      appPassword: "test",
      logger: new ConsoleLogger("error"),
    });
    const app = (adapter as unknown as { app: TeamsApp }).app;
    vi.spyOn(app, "initialize").mockResolvedValue(undefined);
    vi.spyOn(app.graph, "call").mockImplementation(
      call as unknown as typeof app.graph.call
    );
    const chat = new Chat({
      userName: "bot",
      logger: new ConsoleLogger("error"),
      state: createMockState(),
      adapters: { teams: adapter },
    });
    await chat.initialize();
    const thread = chat.thread(groupChatThreadId);

    const ids: string[] = [];
    for await (const message of thread.allMessages) {
      ids.push(message.id);
    }
    expect(ids).toEqual(all.map((message) => message.id));

    const participants = await thread.getParticipants();
    expect(
      participants.map((participant) => participant.userId).sort()
    ).toEqual(["user-0", "user-1", "user-2"]);
  });

  it("keeps team channel reads on the channel endpoints", async () => {
    const context = {
      type: "channel" as const,
      teamId: "team-id",
      channelId: "19:channel@thread.tacv2",
    };
    const channelThreadId = encodeThreadId({
      conversationId: `${context.channelId};messageid=1791000000001`,
      conversationType: "channel",
      serviceUrl: "https://smba.trafficmanager.net/teams/",
    });
    const call = vi.fn(async (endpoint: unknown) => {
      if (endpoint === teams.channels.messages.get) {
        return {
          id: "1791000000001",
          createdDateTime: "2026-01-01T00:00:00Z",
          body: { contentType: "text", content: "root" },
        };
      }
      if (endpoint === teams.channels.messages.replies.list) {
        return {
          value: [
            {
              id: "1791000000002",
              createdDateTime: "2026-01-01T00:01:00Z",
              body: { contentType: "text", content: "reply" },
            },
          ],
        };
      }
      throw new Error("Unexpected Graph endpoint for a channel thread");
    });
    const reader = new TeamsGraphReader({
      attachmentFetchers: createAttachmentFetchers(),
      botId: "test-app",
      graph: { call, http: { get: vi.fn() } } as unknown as GraphClient,
      formatConverter: new TeamsFormatConverter(),
      getGraphContext: async () => context,
      logger: new ConsoleLogger("error"),
    });

    const result = await reader.fetchMessages(channelThreadId, {
      direction: "forward",
      limit: 100,
    });

    expect(result.messages.map((message) => message.text)).toEqual([
      "root",
      "reply",
    ]);
    expect(call).not.toHaveBeenCalledWith(
      chats.messages.list,
      expect.anything()
    );
  });
});
