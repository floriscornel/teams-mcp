import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  createMockMcpServer,
  mockChannel,
  mockChatMessage,
  mockConversationMember,
  mockTeam,
} from "../../test-utils/setup.js";
import type {
  Channel,
  ChatMessage,
  ConversationMember,
  GraphApiResponse,
  Team,
} from "../../types/graph.js";
import type { FileUploadResult } from "../../utils/file-upload.js";
import { registerTeamsTools } from "../teams.js";

// Mock file-upload module
vi.mock("../../utils/file-upload.js", async () => {
  const actual = (await vi.importActual("../../utils/file-upload.js")) as any;
  return {
    ...actual,
    uploadFileToChannel: vi.fn(),
  };
});

describe("Teams Tools", () => {
  let mockServer: any;
  let mockGraphService: any;
  let mockClient: any;

  beforeEach(() => {
    mockServer = createMockMcpServer();
    mockClient = {
      api: vi.fn().mockReturnValue({
        get: vi.fn(),
        post: vi.fn(),
        filter: vi.fn().mockReturnThis(),
        top: vi.fn().mockReturnThis(),
        select: vi.fn().mockReturnThis(),
      }),
    };

    mockGraphService = {
      getClient: vi.fn().mockResolvedValue(mockClient),
    };

    vi.clearAllMocks();
  });

  describe("read-only mode", () => {
    it("should register only read-only tools when readOnly is true", () => {
      registerTeamsTools(mockServer, mockGraphService, true);

      const registeredTools = mockServer.getAllTools();
      expect(registeredTools).toContain("list_teams");
      expect(registeredTools).toContain("list_channels");
      expect(registeredTools).toContain("get_channel_messages");
      expect(registeredTools).toContain("get_channel_message_replies");
      expect(registeredTools).toContain("list_team_members");
      expect(registeredTools).toContain("search_users_for_mentions");
      expect(registeredTools).toContain("download_message_hosted_content");
      expect(registeredTools).toHaveLength(7);

      // Write tools should NOT be registered
      expect(registeredTools).not.toContain("send_channel_message");
      expect(registeredTools).not.toContain("reply_to_channel_message");
      expect(registeredTools).not.toContain("delete_channel_message");
      expect(registeredTools).not.toContain("update_channel_message");
      expect(registeredTools).not.toContain("set_channel_message_reaction");
      expect(registeredTools).not.toContain("unset_channel_message_reaction");
      expect(registeredTools).not.toContain("send_file_to_channel");
    });

    it("should register all 14 tools when readOnly is false", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const registeredTools = mockServer.getAllTools();
      expect(registeredTools).toHaveLength(14);
    });
  });

  describe("list_teams tool", () => {
    it("should register list_teams tool correctly", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      expect(mockServer.registerTool).toHaveBeenCalledWith(
        "list_teams",
        expect.objectContaining({
          title: "List Teams",
          description:
            "List all Microsoft Teams that the current user is a member of. Returns team names, descriptions, and IDs.",
          inputSchema: {},
          annotations: expect.objectContaining({
            readOnlyHint: true,
            destructiveHint: false,
            idempotentHint: true,
            openWorldHint: false,
          }),
        }),
        expect.any(Function)
      );
    });

    it("should return list of joined teams", async () => {
      const teamsResponse: GraphApiResponse<Team> = {
        value: [mockTeam],
      };

      mockClient.api().get.mockResolvedValue(teamsResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_teams");
      const result = await tool.handler();

      expect(mockClient.api).toHaveBeenCalledWith("/me/joinedTeams");
      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: JSON.stringify(
              [
                {
                  id: mockTeam.id,
                  displayName: mockTeam.displayName,
                  description: mockTeam.description,
                  isArchived: mockTeam.isArchived,
                },
              ],
              null,
              2
            ),
          },
        ],
      });
    });

    it("should handle empty teams list", async () => {
      const emptyResponse: GraphApiResponse<Team> = {
        value: [],
      };

      mockClient.api().get.mockResolvedValue(emptyResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_teams");
      const result = await tool.handler();

      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: "No teams found.",
          },
        ],
      });
    });

    it("should handle API errors", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Teams API error"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_teams");
      const result = await tool.handler();

      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: "❌ Error: Teams API error",
          },
        ],
      });
    });
  });

  describe("list_channels tool", () => {
    it("should register list_channels tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_channels");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
    });

    it("should list channels for a team", async () => {
      const channelsResponse: GraphApiResponse<Channel> = {
        value: [mockChannel],
      };

      mockClient.api().get.mockResolvedValue(channelsResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_channels");
      const result = await tool.handler({ teamId: "test-team-id" });

      expect(mockClient.api).toHaveBeenCalledWith("/teams/test-team-id/channels");
      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: JSON.stringify(
              [
                {
                  id: mockChannel.id,
                  displayName: mockChannel.displayName,
                  description: mockChannel.description,
                  membershipType: mockChannel.membershipType,
                },
              ],
              null,
              2
            ),
          },
        ],
      });
    });

    it("should handle empty channels list", async () => {
      mockClient.api().get.mockResolvedValue({ value: [] });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_channels");
      const result = await tool.handler({ teamId: "test-team-id" });

      expect(result.content[0].text).toBe("No channels found in this team.");
    });
  });

  describe("get_channel_messages tool", () => {
    it("should register get_channel_messages tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
      expect(tool.schema.channelId).toBeDefined();
      expect(tool.schema.limit).toBeDefined();
    });

    it("should get channel messages with default limit", async () => {
      const messagesResponse: GraphApiResponse<ChatMessage> = {
        value: [mockChatMessage],
      };

      mockClient.api().get.mockResolvedValue(messagesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        limit: 20, // Explicitly pass the default limit
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages?$top=20"
      );

      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: JSON.stringify(
              {
                totalReturned: 1,
                hasMore: false,
                messages: [
                  {
                    id: mockChatMessage.id,
                    content: mockChatMessage.body?.content,
                    from: mockChatMessage.from?.user?.displayName,
                    createdDateTime: mockChatMessage.createdDateTime,
                    importance: mockChatMessage.importance,
                  },
                ],
              },
              null,
              2
            ),
          },
        ],
      });
    });

    it("should get channel messages with custom limit", async () => {
      const messagesResponse: GraphApiResponse<ChatMessage> = {
        value: [mockChatMessage],
      };

      mockClient.api().get.mockResolvedValue(messagesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        limit: 50,
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages?$top=50"
      );
    });

    it("should handle empty messages", async () => {
      mockClient.api().get.mockResolvedValue({ value: [] });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
      });

      expect(result.content[0].text).toBe("No messages found in this channel.");
    });

    it("should sort messages by creation date (newest first)", async () => {
      const message1 = { ...mockChatMessage, id: "msg1", createdDateTime: "2024-01-01T10:00:00Z" };
      const message2 = { ...mockChatMessage, id: "msg2", createdDateTime: "2024-01-01T12:00:00Z" };
      const message3 = { ...mockChatMessage, id: "msg3", createdDateTime: "2024-01-01T11:00:00Z" };

      const messagesResponse: GraphApiResponse<ChatMessage> = {
        value: [message1, message2, message3], // Unsorted
      };

      mockClient.api().get.mockResolvedValue(messagesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
      });

      const response = JSON.parse(result.content[0].text);
      expect(response.messages[0].id).toBe("msg2"); // Newest first
      expect(response.messages[1].id).toBe("msg3");
      expect(response.messages[2].id).toBe("msg1"); // Oldest last
    });
  });

  describe("send_channel_message tool", () => {
    it("should register send_channel_message tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
      expect(tool.schema.channelId).toBeDefined();
      expect(tool.schema.message).toBeDefined();
      expect(tool.schema.importance).toBeDefined();
    });

    it("should send message with markdown format", async () => {
      const sentMessage = { ...mockChatMessage, id: "markdown-message-id" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "**Bold** _Italic_",
        format: "markdown",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: expect.stringContaining("<strong>Bold</strong>"),
          contentType: "html",
        },
        importance: "normal",
      });
    });

    it("should send message with text format (default)", async () => {
      const sentMessage = { ...mockChatMessage, id: "text-message-id" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Plain text message",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "Plain text message",
          contentType: "text",
        },
        importance: "normal",
      });
    });

    it("should fall back to mention text when user lookup fails", async () => {
      const sentMessage = { ...mockChatMessage, id: "mention-message-id" };
      mockClient.api.mockImplementation((path: string) => {
        if (path.startsWith("/users/")) {
          return {
            select: vi.fn().mockReturnValue({
              get: vi.fn().mockRejectedValue(new Error("lookup failed")),
            }),
          };
        }
        return {
          post: vi.fn().mockResolvedValue(sentMessage),
        };
      });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Ping @alex.chen",
        mentions: [{ mention: "alex.chen", userId: "unknown-id" }],
      });

      expect(result.content[0].text).toContain("Mentions: alex.chen");
    });

    it("update_channel_message falls back to mention text when lookup fails", async () => {
      const sentMessage = { ...mockChatMessage, id: "updated-mention-id" };
      mockClient.api.mockImplementation((path: string) => {
        if (path.startsWith("/users/")) {
          return {
            select: vi.fn().mockReturnValue({
              get: vi.fn().mockRejectedValue(new Error("lookup failed")),
            }),
          };
        }
        return {
          patch: vi.fn().mockResolvedValue(sentMessage),
        };
      });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "Updated ping @alex.chen",
        mentions: [{ mention: "alex.chen", userId: "unknown-id" }],
      });

      expect(result.content[0].text).toContain("Mentions: alex.chen");
    });

    it("download_message_hosted_content reports unknown errors for non-Error throws", async () => {
      (mockGraphService.getClient as ReturnType<typeof vi.fn>).mockRejectedValueOnce(42);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
      });

      expect(result.content[0].text).toContain("Unknown error occurred");
    });

    it("should send message with custom importance", async () => {
      const sentMessage = { ...mockChatMessage, id: "new-message-id" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Urgent update!",
        importance: "urgent",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "Urgent update!",
          contentType: "text",
        },
        importance: "urgent",
      });
    });

    it("should handle send message errors", async () => {
      mockClient.api().post.mockRejectedValue(new Error("Send failed"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Test message",
      });

      expect(result.content[0].text).toContain("❌ Failed to send message: Send failed");
    });

    it("should send message with @mentions", async () => {
      const sentMessage = { ...mockChatMessage, id: "mention-message-id" };
      const getUserResponse = { displayName: "Test User" };

      mockClient.api().post.mockResolvedValue(sentMessage);
      mockClient.api().get.mockResolvedValue(getUserResponse);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValue(sentMessage),
        get: vi.fn().mockResolvedValue(getUserResponse),
        select: vi.fn().mockReturnThis(),
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Hello @testuser!",
        format: "text",
        mentions: [{ mention: "@testuser", userId: "user-id-123" }],
      });

      expect(result.content[0].text).toContain("✅ Message sent successfully");
    });

    it("should handle mention user lookup failure gracefully", async () => {
      const sentMessage = { ...mockChatMessage, id: "mention-fail-message-id" };

      mockClient.api().post.mockResolvedValue(sentMessage);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValue(sentMessage),
        get: vi.fn().mockRejectedValue(new Error("User not found")),
        select: vi.fn().mockReturnThis(),
      });

      const consoleWarnSpy = vi.spyOn(console, "warn").mockImplementation(() => {
        // Intentionally empty to suppress console output during tests
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Hello @unknown!",
        format: "text",
        mentions: [{ mention: "@unknown", userId: "unknown-id" }],
      });

      expect(consoleWarnSpy).toHaveBeenCalledWith(
        expect.stringContaining("Could not resolve user unknown-id")
      );
      expect(result.content[0].text).toContain("✅ Message sent successfully");

      consoleWarnSpy.mockRestore();
    });

    it("should send message with image from URL", async () => {
      const sentMessage = { ...mockChatMessage, id: "image-message-id" };
      const hostedContent = { id: "hosted-id-123" };

      mockClient.api().post.mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentMessage);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentMessage),
        header: vi.fn().mockReturnThis(),
      });

      global.fetch = vi.fn().mockResolvedValue({
        ok: true,
        arrayBuffer: async () => new ArrayBuffer(8),
        headers: new Map([["content-type", "image/png"]]),
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Check this out!",
        format: "text",
        imageUrl: "https://example.com/image.png",
      });

      expect(result.content[0].text).toContain("✅ Message sent successfully");
    });

    it("should handle image download failure", async () => {
      global.fetch = vi.fn().mockResolvedValue({
        ok: false,
        status: 404,
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Check this out!",
        format: "text",
        imageUrl: "https://example.com/missing.png",
      });

      expect(result.content[0].text).toContain("❌ Failed to download image from URL");
      expect(result.isError).toBe(true);
    });

    it("should send message with base64 image data", async () => {
      const sentMessage = { ...mockChatMessage, id: "base64-image-id" };
      const hostedContent = { id: "hosted-id-456" };

      mockClient.api().post.mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentMessage);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentMessage),
        header: vi.fn().mockReturnThis(),
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Image attachment!",
        format: "text",
        imageData:
          "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
        imageContentType: "image/png",
        imageFileName: "test.png",
      });

      expect(result.content[0].text).toContain("✅ Message sent successfully");
    });

    it("should reject unsupported image types", async () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "Image attachment!",
        format: "text",
        imageData: "base64data",
        imageContentType: "image/bmp",
      });

      expect(result.content[0].text).toContain("❌ Failed to upload image attachment");
      expect(result.isError).toBe(true);
    });

    it("should send reply with markdown format", async () => {
      const sentReply = { ...mockChatMessage, id: "markdown-reply-id" };
      mockClient.api().post.mockResolvedValue(sentReply);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "message-id",
        message: "**Bold** reply",
        format: "markdown",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: expect.stringContaining("<strong>Bold</strong>"),
          contentType: "html",
        },
        importance: "normal",
      });
    });
  });

  describe("get_channel_message_replies tool", () => {
    it("should register get_channel_message_replies tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_message_replies");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
      expect(tool.schema.channelId).toBeDefined();
      expect(tool.schema.messageId).toBeDefined();
      expect(tool.schema.limit).toBeDefined();
    });

    it("should get message replies", async () => {
      const repliesResponse: GraphApiResponse<ChatMessage> = {
        value: [mockChatMessage],
      };

      mockClient.api().get.mockResolvedValue(repliesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_message_replies");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        limit: 10,
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/test-message-id/replies?$top=10"
      );

      const response = JSON.parse(result.content[0].text);
      expect(response.parentMessageId).toBe("test-message-id");
      expect(response.totalReplies).toBe(1);
      expect(response.replies).toHaveLength(1);
    });

    it("should handle no replies found", async () => {
      mockClient.api().get.mockResolvedValue({ value: [] });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_message_replies");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
      });

      expect(result.content[0].text).toBe("No replies found for this message.");
    });

    it("should handle get replies errors", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Message not found"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_message_replies");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "invalid-message-id",
      });

      expect(result.content[0].text).toContain("❌ Error: Message not found");
    });
  });

  describe("reply_to_channel_message tool", () => {
    it("should register reply_to_channel_message tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
      expect(tool.schema.channelId).toBeDefined();
      expect(tool.schema.messageId).toBeDefined();
      expect(tool.schema.message).toBeDefined();
      expect(tool.schema.importance).toBeDefined();
    });

    it("should reply to a message with default importance", async () => {
      mockClient.api().post.mockResolvedValue({ id: "reply-123" });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "This is a reply",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/test-message-id/replies"
      );
      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "This is a reply",
          contentType: "text",
        },
        importance: "normal",
      });
      expect(result.content[0].text).toBe("✅ Reply sent successfully. Reply ID: reply-123");
    });

    it("should reply to a message with custom importance", async () => {
      mockClient.api().post.mockResolvedValue({ id: "reply-456" });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const _result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "Urgent reply!",
        importance: "urgent",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "Urgent reply!",
          contentType: "text",
        },
        importance: "urgent",
      });
    });

    it("should handle reply errors", async () => {
      mockClient.api().post.mockRejectedValue(new Error("Reply failed"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "Test reply",
      });

      expect(result.content[0].text).toContain("❌ Failed to send reply: Reply failed");
    });

    it("should reply with markdown format", async () => {
      mockClient.api().post.mockResolvedValue({ id: "reply-md" });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "**Reply** _Markdown_",
        format: "markdown",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: expect.stringContaining("<strong>Reply</strong>"),
          contentType: "html",
        },
        importance: "normal",
      });
    });

    it("should reply with text format (default)", async () => {
      const sentReply = { ...mockChatMessage, id: "text-reply-id" };
      mockClient.api().post.mockResolvedValue(sentReply);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "message-id",
        message: "Plain text reply",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "Plain text reply",
          contentType: "text",
        },
        importance: "normal",
      });
    });

    it("should fallback to text for invalid format in reply", async () => {
      mockClient.api().post.mockResolvedValue({ id: "reply-fallback" });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "test-message-id",
        message: "Fallback reply",
        format: "invalid-format",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "Fallback reply",
          contentType: "text",
        },
        importance: "normal",
      });
    });

    it("should reply with @mentions", async () => {
      const sentReply = { id: "mention-reply-id" };
      const getUserResponse = { displayName: "Mentioned User" };

      mockClient.api().post.mockResolvedValue(sentReply);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValue(sentReply),
        get: vi.fn().mockResolvedValue(getUserResponse),
        select: vi.fn().mockReturnThis(),
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "parent-message-id",
        message: "Thanks @user!",
        format: "text",
        mentions: [{ mention: "@user", userId: "user-123" }],
      });

      expect(result.content[0].text).toContain("✅ Reply sent successfully");
    });

    it("should reply with image from URL", async () => {
      const sentReply = { id: "image-reply-id" };
      const hostedContent = { id: "hosted-789" };

      mockClient.api().post.mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentReply);
      mockClient.api = vi.fn().mockReturnValue({
        post: vi.fn().mockResolvedValueOnce(hostedContent).mockResolvedValueOnce(sentReply),
        header: vi.fn().mockReturnThis(),
      });

      global.fetch = vi.fn().mockResolvedValue({
        ok: true,
        arrayBuffer: async () => new ArrayBuffer(8),
        headers: new Map([["content-type", "image/jpeg"]]),
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "parent-message-id",
        message: "See attached",
        format: "text",
        imageUrl: "https://example.com/reply-image.jpg",
      });

      expect(result.content[0].text).toContain("✅ Reply sent successfully");
    });

    it("should handle image upload failure in reply", async () => {
      global.fetch = vi.fn().mockResolvedValue({
        ok: false,
        status: 500,
      });

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("reply_to_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "parent-message-id",
        message: "Failed image",
        format: "text",
        imageUrl: "https://example.com/broken.jpg",
      });

      expect(result.content[0].text).toContain("❌ Failed to download image from URL");
      expect(result.isError).toBe(true);
    });
  });

  describe("update_channel_message tool", () => {
    it("should update channel message with text content", async () => {
      const mockApiChain = {
        patch: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
        post: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        message: "Updated message",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123"
      );
      expect(mockApiChain.patch).toHaveBeenCalledWith({
        body: {
          content: "Updated message",
          contentType: "text",
        },
      });
      expect(result.content[0].text).toBe(
        "✅ Channel message updated successfully. Message ID: msg-123"
      );
    });

    it("should update channel message with explicit importance", async () => {
      const mockApiChain = {
        patch: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
        post: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        message: "Urgent update",
        importance: "urgent",
      });

      expect(mockApiChain.patch).toHaveBeenCalledWith({
        body: {
          content: "Urgent update",
          contentType: "text",
        },
        importance: "urgent",
      });
    });

    it("should update channel message with markdown format", async () => {
      const mockApiChain = {
        patch: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
        post: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        message: "**Bold** _Italic_",
        format: "markdown",
      });

      expect(mockApiChain.patch).toHaveBeenCalledWith({
        body: {
          content: expect.stringContaining("<strong>Bold</strong>"),
          contentType: "html",
        },
      });
      expect(result.content[0].text).toContain("✅ Channel message updated successfully");
    });

    it("should update channel message with mentions", async () => {
      const mockPatchChain = {
        patch: vi.fn().mockResolvedValue(undefined),
      };
      const mockUserChain = {
        select: vi.fn().mockReturnValue({
          get: vi.fn().mockResolvedValue({ displayName: "Test User" }),
        }),
      };

      mockClient.api = vi.fn().mockImplementation((url: string) => {
        if (url.startsWith("/users/")) {
          return mockUserChain;
        }
        return mockPatchChain;
      });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        message: "Hello @testuser!",
        mentions: [{ mention: "@testuser", userId: "user-id-123" }],
      });

      expect(mockClient.api).toHaveBeenCalledWith("/users/user-id-123");
      expect(mockPatchChain.patch).toHaveBeenCalledWith(
        expect.objectContaining({
          body: expect.objectContaining({ contentType: "html" }),
          mentions: expect.any(Array),
        })
      );
      expect(result.content[0].text).toContain("✅ Channel message updated successfully");
      expect(result.content[0].text).toContain("Mentions:");
    });

    it("should handle update channel message errors", async () => {
      const mockApiChain = {
        patch: vi.fn().mockRejectedValue(new Error("Forbidden")),
        get: vi.fn(),
        post: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("update_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        message: "Updated",
      });

      expect(result.content[0].text).toBe("❌ Failed to update channel message: Forbidden");
      expect(result.isError).toBe(true);
    });
  });

  describe("delete_channel_message tool", () => {
    it("should soft delete a channel message", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("delete_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/softDelete"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({});
      expect(result.content[0].text).toBe("✅ Message deleted successfully. Message ID: msg-123");
    });

    it("should soft delete a reply message", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("delete_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        replyId: "reply-456",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/replies/reply-456/softDelete"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({});
      expect(result.content[0].text).toBe("✅ Reply deleted successfully. Reply ID: reply-456");
    });

    it("should handle delete channel message errors", async () => {
      const mockApiChain = {
        post: vi.fn().mockRejectedValue(new Error("Not found")),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("delete_channel_message");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
      });

      expect(result.content[0].text).toBe("❌ Failed to delete message: Not found");
      expect(result.isError).toBe(true);
    });
  });

  describe("list_team_members tool", () => {
    it("should register list_team_members tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_team_members");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
    });

    it("should list team members", async () => {
      const membersResponse: GraphApiResponse<ConversationMember> = {
        value: [mockConversationMember],
      };

      mockClient.api().get.mockResolvedValue(membersResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_team_members");
      const result = await tool.handler({ teamId: "test-team-id" });

      expect(mockClient.api).toHaveBeenCalledWith("/teams/test-team-id/members");
      expect(result).toEqual({
        content: [
          {
            type: "text",
            text: JSON.stringify(
              [
                {
                  id: mockConversationMember.id,
                  displayName: mockConversationMember.displayName,
                  roles: mockConversationMember.roles,
                },
              ],
              null,
              2
            ),
          },
        ],
      });
    });

    it("should handle empty members list", async () => {
      mockClient.api().get.mockResolvedValue({ value: [] });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_team_members");
      const result = await tool.handler({ teamId: "test-team-id" });

      expect(result.content[0].text).toBe("No members found in this team.");
    });

    it("should handle list members errors", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Team not found"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_team_members");
      const result = await tool.handler({ teamId: "invalid-team-id" });

      expect(result.content[0].text).toContain("❌ Error: Team not found");
    });
  });

  describe("error handling", () => {
    it("should handle authentication errors in all tools", async () => {
      const authError = new Error("Not authenticated");
      mockGraphService.getClient.mockRejectedValue(authError);
      registerTeamsTools(mockServer, mockGraphService, false);

      const testCases = [
        { tool: "list_teams", params: {}, expectedError: "❌ Error: Not authenticated" },
        {
          tool: "list_channels",
          params: { teamId: "test" },
          expectedError: "❌ Error: Not authenticated",
        },
        {
          tool: "get_channel_messages",
          params: { teamId: "test", channelId: "test" },
          expectedError: "❌ Error: Not authenticated",
        },
        {
          tool: "send_channel_message",
          params: { teamId: "test", channelId: "test", message: "test" },
          expectedError: "❌ Failed to send message: Not authenticated",
        },
        {
          tool: "list_team_members",
          params: { teamId: "test" },
          expectedError: "❌ Error: Not authenticated",
        },
      ];

      for (const { tool: toolName, params, expectedError } of testCases) {
        const tool = mockServer.getTool(toolName);
        const result = await tool.handler(params);
        expect(result.content[0].text).toContain(expectedError);
      }
    });

    it("should handle unknown errors", async () => {
      mockClient.api().get.mockRejectedValue("String error");
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_teams");
      const result = await tool.handler();

      expect(result.content[0].text).toBe("❌ Error: Unknown error occurred");
    });
  });

  describe("input validation", () => {
    it("should handle invalid team IDs", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Team not found"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("list_channels");
      const result = await tool.handler({ teamId: "invalid-team-id" });

      expect(result.content[0].text).toContain("❌ Error: Team not found");
    });

    it("should handle invalid channel IDs", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Channel not found"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "invalid-channel-id",
      });

      expect(result.content[0].text).toContain("❌ Error: Channel not found");
    });

    it("should handle empty message content", async () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_channel_message");
      const _result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        message: "",
      });

      expect(mockClient.api().post).toHaveBeenCalledWith({
        body: {
          content: "",
          contentType: "text",
        },
        importance: "normal",
      });
    });
  });

  describe("message content handling", () => {
    it("should handle messages with missing body content", async () => {
      const messageWithoutBody = { ...mockChatMessage, body: undefined };
      const messagesResponse: GraphApiResponse<ChatMessage> = {
        value: [messageWithoutBody],
      };

      mockClient.api().get.mockResolvedValue(messagesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
      });

      const response = JSON.parse(result.content[0].text);
      expect(response.messages[0].content).toBeUndefined();
    });

    it("should handle messages with missing from user", async () => {
      const messageWithoutFrom = { ...mockChatMessage, from: undefined };
      const messagesResponse: GraphApiResponse<ChatMessage> = {
        value: [messageWithoutFrom],
      };

      mockClient.api().get.mockResolvedValue(messagesResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("get_channel_messages");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
      });

      const response = JSON.parse(result.content[0].text);
      expect(response.messages[0].from).toBeUndefined();
    });
  });

  describe("search_users_for_mentions tool", () => {
    it("should register search_users_for_mentions tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("search_users_for_mentions");
      expect(tool).toBeDefined();
      expect(tool.schema.query).toBeDefined();
      expect(tool.schema.limit).toBeDefined();
    });

    it("should search for users", async () => {
      const usersResponse = {
        value: [
          {
            id: "user-1",
            displayName: "John Doe",
            userPrincipalName: "john.doe@example.com",
          },
          {
            id: "user-2",
            displayName: "Jane Smith",
            userPrincipalName: "jane.smith@example.com",
          },
        ],
      };

      mockClient.api().get.mockResolvedValue(usersResponse);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("search_users_for_mentions");
      const result = await tool.handler({ query: "john" });

      const response = JSON.parse(result.content[0].text);
      expect(response.totalResults).toBe(2);
      expect(response.users[0].displayName).toBe("John Doe");
      expect(response.users[0].mentionText).toBe("john.doe");
    });

    it("should handle no users found", async () => {
      mockClient.api().get.mockResolvedValue({ value: [] });
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("search_users_for_mentions");
      const result = await tool.handler({ query: "nonexistent" });

      expect(result.content[0].text).toContain('No users found matching "nonexistent"');
    });

    it("should handle search errors gracefully", async () => {
      mockClient.api().get.mockRejectedValue(new Error("Search failed"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("search_users_for_mentions");
      const result = await tool.handler({ query: "test" });

      // searchUsers catches errors and returns empty array, so "No users found" is expected
      expect(result.content[0].text).toContain('No users found matching "test"');
    });
  });

  describe("download_message_hosted_content tool", () => {
    it("should register download_message_hosted_content tool with correct schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      expect(tool).toBeDefined();
      expect(tool.schema.teamId).toBeDefined();
      expect(tool.schema.channelId).toBeDefined();
      expect(tool.schema.messageId).toBeDefined();
    });

    it("should handle message not found", async () => {
      mockClient.api().get.mockResolvedValue(null);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "invalid-msg",
      });

      expect(result.content[0].text).toContain("❌ Message not found");
      expect(result.isError).toBe(true);
    });

    it("should handle no attachments in message", async () => {
      const message = {
        id: "msg-1",
        body: { content: "Plain text message" },
      };

      mockClient.api().get.mockResolvedValue(message);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-1",
      });

      expect(result.content[0].text).toContain("❌ No hosted content found");
      expect(result.isError).toBe(true);
    });

    it("should include replyId parameter in schema", () => {
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      expect(tool.schema.replyId).toBeDefined();
    });

    it("should download voice messages from audio card attachments", async () => {
      const audioData = Buffer.from("\0\0\0\x18ftypmp42", "latin1");
      const mockApiChain = {
        get: vi.fn(),
        responseType: vi.fn().mockReturnThis(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      mockApiChain.get
        .mockResolvedValueOnce({
          id: "msg-1",
          body: { content: '<div><attachment id="att1"></attachment></div>' },
          attachments: [
            {
              id: "att1",
              contentType: "application/vnd.microsoft.card.audio",
              content: JSON.stringify({
                duration: "PT1M32S",
                media: [
                  {
                    url: "https://graph.microsoft.com/v1.0/teams/t1/channels/c1/messages/msg-1/hostedContents/voice1/$value",
                  },
                ],
              }),
            },
          ],
        })
        .mockResolvedValueOnce(audioData);

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      const result = await tool.handler({
        teamId: "t1",
        channelId: "c1",
        messageId: "msg-1",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/t1/channels/c1/messages/msg-1/hostedContents/voice1/$value"
      );
      const parsed = JSON.parse(result.content[0].text);
      expect(parsed.successCount).toBe(1);
      expect(parsed.contents[0].contentType).toBe("audio/mp4");
    });

    it("should use reply endpoint when replyId is provided", async () => {
      const replyMessage = {
        id: "reply-1",
        body: {
          content:
            '<img src="https://graph.microsoft.com/v1.0/teams/t1/channels/c1/messages/msg-1/replies/reply-1/hostedContents/content123/$value" />',
        },
      };

      const pngHeader = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a]);
      const mockApiChain = {
        get: vi.fn(),
        responseType: vi.fn().mockReturnThis(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      mockApiChain.get.mockResolvedValueOnce(replyMessage).mockResolvedValueOnce(pngHeader.buffer);

      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("download_message_hosted_content");
      const result = await tool.handler({
        teamId: "t1",
        channelId: "c1",
        messageId: "msg-1",
        replyId: "reply-1",
      });

      // Verify the correct API endpoints were called
      const apiCalls = mockClient.api.mock.calls.map((call: any) => call[0]);
      expect(apiCalls).toContain("/teams/t1/channels/c1/messages/msg-1/replies/reply-1");
      expect(apiCalls).toContain(
        "/teams/t1/channels/c1/messages/msg-1/replies/reply-1/hostedContents/content123/$value"
      );

      const parsed = JSON.parse(result.content[0].text);
      expect(parsed.replyId).toBe("reply-1");
      expect(parsed.successCount).toBe(1);
    });
  });

  describe("set_channel_message_reaction tool", () => {
    it("should set a reaction on a channel message", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("set_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "like",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/setReaction"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({ reactionType: "like" });
      expect(result.content[0].text).toBe("✅ Reaction like added to message msg-123.");
    });

    it("should set a reaction on a reply", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("set_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "👍",
        replyId: "reply-456",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/replies/reply-456/setReaction"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({ reactionType: "👍" });
      expect(result.content[0].text).toBe("✅ Reaction 👍 added to reply reply-456.");
    });

    it("should handle set reaction errors", async () => {
      const mockApiChain = {
        post: vi.fn().mockRejectedValue(new Error("Forbidden")),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("set_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "like",
      });

      expect(result.content[0].text).toBe("❌ Failed to set reaction: Forbidden");
      expect(result.isError).toBe(true);
    });
  });

  describe("unset_channel_message_reaction tool", () => {
    it("should unset a reaction on a channel message", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("unset_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "like",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/unsetReaction"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({ reactionType: "like" });
      expect(result.content[0].text).toBe("✅ Reaction like removed from message msg-123.");
    });

    it("should unset a reaction on a reply", async () => {
      const mockApiChain = {
        post: vi.fn().mockResolvedValue(undefined),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("unset_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "heart",
        replyId: "reply-456",
      });

      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/msg-123/replies/reply-456/unsetReaction"
      );
      expect(mockApiChain.post).toHaveBeenCalledWith({ reactionType: "heart" });
      expect(result.content[0].text).toBe("✅ Reaction heart removed from reply reply-456.");
    });

    it("should handle unset reaction errors", async () => {
      const mockApiChain = {
        post: vi.fn().mockRejectedValue(new Error("Not found")),
        get: vi.fn(),
      };
      mockClient.api = vi.fn().mockReturnValue(mockApiChain);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("unset_channel_message_reaction");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        messageId: "msg-123",
        reactionType: "like",
      });

      expect(result.content[0].text).toBe("❌ Failed to unset reaction: Not found");
      expect(result.isError).toBe(true);
    });
  });

  describe("send_file_to_channel tool", () => {
    it("should upload file and send message successfully", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 2048,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      const sentMessage = { ...mockChatMessage, id: "filemsg-channel-1" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
      });

      expect(result.content[0].text).toContain("✅ File sent successfully to channel.");
      expect(result.content[0].text).toContain("report.pdf");
      expect(result.content[0].text).toContain("Message ID: filemsg-channel-1");

      // Verify the message payload includes attachment tag and reference
      expect(mockClient.api().post).toHaveBeenCalledWith(
        expect.objectContaining({
          body: expect.objectContaining({
            content: expect.stringContaining('<attachment id="AAAA-BBBB-CCCC"></attachment>'),
            contentType: "html",
          }),
          attachments: [
            {
              id: "AAAA-BBBB-CCCC",
              contentType: "reference",
              contentUrl: "https://sharepoint.com/file.pdf",
              name: "report.pdf",
            },
          ],
        })
      );
    });

    it("should include optional message with HTML escaping for plain text", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 1024,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      const sentMessage = { ...mockChatMessage, id: "filemsg-channel-2" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
        message: "Check <this> & report",
      });

      expect(result.content[0].text).toContain("✅ File sent successfully to channel.");

      // Plain text should be HTML-escaped
      const postPayload = mockClient.api().post.mock.calls[0][0];
      expect(postPayload.body.content).toContain("Check &lt;this&gt; &amp; report");
      expect(postPayload.body.content).toContain('<attachment id="AAAA-BBBB-CCCC"></attachment>');
    });

    it("should handle markdown format for message", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 1024,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      const sentMessage = { ...mockChatMessage, id: "filemsg-channel-3" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
        message: "**Bold** report",
        format: "markdown",
      });

      expect(result.content[0].text).toContain("✅ File sent successfully to channel.");

      const postPayload = mockClient.api().post.mock.calls[0][0];
      expect(postPayload.body.content).toContain("<strong>Bold</strong>");
      expect(postPayload.body.contentType).toBe("html");
    });

    it("should handle upload errors", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      vi.mocked(uploadFileToChannel).mockRejectedValue(new Error("File not found"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/nonexistent.pdf",
      });

      expect(result.content[0].text).toBe("❌ Failed to send file: File not found");
      expect(result.isError).toBe(true);
    });

    it("should handle message send errors after successful upload", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 1024,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      mockClient.api().post.mockRejectedValue(new Error("Forbidden"));
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
      });

      expect(result.content[0].text).toBe("❌ Failed to send file: Forbidden");
      expect(result.isError).toBe(true);
    });

    it("should send file as reply when messageId is provided", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 2048,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      const sentMessage = { ...mockChatMessage, id: "filemsg-reply-1" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
        messageId: "parent-msg-123",
      });

      expect(result.content[0].text).toContain(
        "✅ File sent successfully to channel (reply to parent-msg-123)."
      );
      expect(result.content[0].text).toContain("report.pdf");
      expect(result.content[0].text).toContain("Message ID: filemsg-reply-1");

      // Verify it used the replies endpoint
      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages/parent-msg-123/replies"
      );
    });

    it("should use messages endpoint when messageId is not provided", async () => {
      const { uploadFileToChannel } = await import("../../utils/file-upload.js");

      const mockUploadResult: FileUploadResult = {
        webUrl: "https://sharepoint.com/file.pdf",
        attachmentId: "AAAA-BBBB-CCCC",
        fileName: "report.pdf",
        fileSize: 1024,
        mimeType: "application/pdf",
      };
      vi.mocked(uploadFileToChannel).mockResolvedValue(mockUploadResult);

      const sentMessage = { ...mockChatMessage, id: "filemsg-new-1" };
      mockClient.api().post.mockResolvedValue(sentMessage);
      registerTeamsTools(mockServer, mockGraphService, false);

      const tool = mockServer.getTool("send_file_to_channel");
      const result = await tool.handler({
        teamId: "test-team-id",
        channelId: "test-channel-id",
        filePath: "/tmp/report.pdf",
      });

      expect(result.content[0].text).toContain("✅ File sent successfully to channel.");
      expect(result.content[0].text).not.toContain("reply to");

      // Verify it used the messages endpoint (not replies)
      expect(mockClient.api).toHaveBeenCalledWith(
        "/teams/test-team-id/channels/test-channel-id/messages"
      );
    });
  });
});
