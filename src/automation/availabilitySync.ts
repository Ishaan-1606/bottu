import { IMessageActivity } from "@microsoft/teams.api";
import { ChatPrompt } from "@microsoft/teams.ai";
import { ILogger } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { getModelConfig } from "../utils/config";
import { MessageContext } from "../utils/messageContext";
import { MessageRecord } from "../storage/types";
import { AVAILABILITY_EXTRACTION_PROMPT } from "./availabilityPrompt";

const IST_OFFSET_MS = 5.5 * 60 * 60 * 1000;
const IST_WINDOW_START_HOUR = 6;
const IST_WINDOW_END_HOUR = 20;
const CONFIDENCE_THRESHOLD = 0.67;
const TARGET_CHANNEL_NAME = "xyz";

interface AvailabilityExtractionRecord {
  name: string;
  availability: "y" | "n";
  dateOfAvailability: string;
  dateOfNonAvailability: string;
  confidence: number;
  sourceMessageId: string;
  sourceTimestamp: string;
}

interface AvailabilityExtractionResponse {
  records: AvailabilityExtractionRecord[];
}

interface FlowRecord {
  name: string;
  "availability(y/n)": "y" | "n";
  "date of availability": string;
  "date of non-availability": string;
  confidence: number;
  sourceMessageId: string;
  sourceTimestamp: string;
}

interface FlowPayload {
  channelName: string;
  windowStartIst: string;
  windowEndIst: string;
  generatedAt: string;
  dedupeKey: string;
  records: FlowRecord[];
}

/**
 * Handles fully automatic availability extraction and Power Automate dispatch.
 * It runs when messages arrive, filters scope (channel/time), extracts signals,
 * and posts a normalized payload for Excel row updates.
 */
export class AvailabilitySyncService {
  private readonly modelConfig = getModelConfig("default");
  private readonly lastFingerprintByConversation = new Map<string, string>();

  constructor(private readonly logger: ILogger) {}

  async processIncomingMessage(
    activity: IMessageActivity,
    context: MessageContext
  ): Promise<void> {
    // Only channel messages are considered for this automation.
    if (activity.conversation.conversationType !== "channel") {
      return;
    }

    // Scope to the user-provided channel name.
    const incomingChannelName = this.readChannelName(activity).toLowerCase();
    if (incomingChannelName !== TARGET_CHANNEL_NAME) {
      return;
    }

    // Enforce the IST processing window (06:00 to 20:00).
    const window = this.getIstWindowUtc(new Date());
    if (!window.isInsideWindow) {
      return;
    }

    // Pull same-day messages from the conversation memory (already persisted in DB).
    const dayMessages = await context.memory.getMessagesByTimeRange(
      window.startUtc.toISOString(),
      window.endUtc.toISOString()
    );

    // Keep only non-trivial candidate messages before model extraction.
    const candidateMessages = dayMessages.filter((message) => this.isNonTrivialCandidate(message));
    if (candidateMessages.length === 0) {
      return;
    }

    // Skip redundant processing when message set has not changed.
    const fingerprint = this.buildFingerprint(candidateMessages);
    const previousFingerprint = this.lastFingerprintByConversation.get(context.conversationId);
    if (previousFingerprint === fingerprint) {
      return;
    }

    const extracted = await this.extractAvailabilityRecords(candidateMessages, window.startIstDate);
    const filtered = extracted.records.filter(
      (record) => record.confidence >= CONFIDENCE_THRESHOLD
    );
    if (filtered.length === 0) {
      this.lastFingerprintByConversation.set(context.conversationId, fingerprint);
      return;
    }

    // Deduplicate by Name + Date for idempotent sheet updates.
    const merged = this.mergeByNameAndDate(filtered);
    const flowPayload: FlowPayload = {
      channelName: TARGET_CHANNEL_NAME,
      windowStartIst: this.toIstIsoString(window.startUtc),
      windowEndIst: this.toIstIsoString(window.endUtc),
      generatedAt: new Date().toISOString(),
      dedupeKey: "name+date",
      records: merged.map((record) => ({
        name: record.name,
        "availability(y/n)": record.availability,
        "date of availability": record.dateOfAvailability,
        "date of non-availability": record.dateOfNonAvailability,
        confidence: record.confidence,
        sourceMessageId: record.sourceMessageId,
        sourceTimestamp: record.sourceTimestamp,
      })),
    };

    await this.sendToPowerAutomate(flowPayload);
    this.lastFingerprintByConversation.set(context.conversationId, fingerprint);
  }

  private readChannelName(activity: IMessageActivity): string {
    const channelData = activity.channelData as
      | { channel?: { name?: string } }
      | undefined;
    return channelData?.channel?.name ?? "";
  }

  private isNonTrivialCandidate(message: MessageRecord): boolean {
    const lower = (message.content ?? "").toLowerCase().trim();

    // Ignore empty and model-generated entries.
    if (!lower || message.role !== "user") {
      return false;
    }

    // Heuristic keywords to reduce noisy inputs before model extraction.
    const availabilitySignals = [
      "free",
      "available",
      "unavailable",
      "cannot",
      "can't",
      "wont",
      "won't",
      "ooo",
      "leave",
      "pto",
      "vacation",
      "take the meet",
      "take meeting",
      "join",
      "not available",
    ];

    return availabilitySignals.some((signal) => lower.includes(signal));
  }

  private buildFingerprint(messages: MessageRecord[]): string {
    return messages
      .map((message) => `${message.activity_id}:${message.timestamp}:${message.content}`)
      .join("|");
  }

  private getIstWindowUtc(nowUtc: Date): {
    startUtc: Date;
    endUtc: Date;
    startIstDate: string;
    isInsideWindow: boolean;
  } {
    // Shift UTC clock to IST clock by offset, then read UTC parts from shifted time.
    const nowIstShifted = new Date(nowUtc.getTime() + IST_OFFSET_MS);
    const year = nowIstShifted.getUTCFullYear();
    const month = nowIstShifted.getUTCMonth();
    const day = nowIstShifted.getUTCDate();

    // Build IST day boundaries, then convert back to UTC.
    const startUtc = new Date(
      Date.UTC(year, month, day, IST_WINDOW_START_HOUR, 0, 0, 0) - IST_OFFSET_MS
    );
    const endUtc = new Date(Date.UTC(year, month, day, IST_WINDOW_END_HOUR, 0, 0, 0) - IST_OFFSET_MS);

    const startIstDate = `${year}-${String(month + 1).padStart(2, "0")}-${String(day).padStart(
      2,
      "0"
    )}`;
    const isInsideWindow = nowUtc >= startUtc && nowUtc <= endUtc;

    return { startUtc, endUtc, startIstDate, isInsideWindow };
  }

  private toIstIsoString(utcDate: Date): string {
    const shifted = new Date(utcDate.getTime() + IST_OFFSET_MS);
    return shifted.toISOString().replace("Z", "+05:30");
  }

  private async extractAvailabilityRecords(
    messages: MessageRecord[],
    defaultIstDate: string
  ): Promise<AvailabilityExtractionResponse> {
    const prompt = new ChatPrompt({
      instructions: AVAILABILITY_EXTRACTION_PROMPT,
      model: new OpenAIChatModel({
        model: this.modelConfig.model,
        apiKey: this.modelConfig.apiKey,
        endpoint: this.modelConfig.endpoint,
        apiVersion: this.modelConfig.apiVersion,
      }),
    });

    const modelInput = JSON.stringify(
      {
        threshold: CONFIDENCE_THRESHOLD,
        defaultDateIst: defaultIstDate,
        messages: messages.map((message) => ({
          activity_id: message.activity_id,
          name: message.name,
          timestamp: message.timestamp,
          content: message.content,
        })),
      },
      null,
      2
    );

    const response = await prompt.send(modelInput);
    const parsed = this.safeParseResponse(response.content ?? "");
    return parsed;
  }

  private safeParseResponse(content: string): AvailabilityExtractionResponse {
    try {
      const parsed = JSON.parse(content) as AvailabilityExtractionResponse;
      if (!parsed.records || !Array.isArray(parsed.records)) {
        return { records: [] };
      }
      return parsed;
    } catch (error) {
      this.logger.warn(
        `Availability extraction response was not valid JSON. Content: ${content.slice(0, 300)}`
      );
      return { records: [] };
    }
  }

  private mergeByNameAndDate(
    records: AvailabilityExtractionRecord[]
  ): AvailabilityExtractionRecord[] {
    const byKey = new Map<string, AvailabilityExtractionRecord>();

    for (const record of records) {
      const effectiveDate = record.dateOfAvailability || record.dateOfNonAvailability;
      const key = `${record.name.trim().toLowerCase()}::${effectiveDate}`;
      const existing = byKey.get(key);

      if (!existing) {
        byKey.set(key, record);
        continue;
      }

      // Prefer higher confidence; if tied, prefer newer message timestamp.
      if (record.confidence > existing.confidence) {
        byKey.set(key, record);
        continue;
      }

      if (
        record.confidence === existing.confidence &&
        new Date(record.sourceTimestamp).getTime() > new Date(existing.sourceTimestamp).getTime()
      ) {
        byKey.set(key, record);
      }
    }

    return [...byKey.values()];
  }

  private async sendToPowerAutomate(payload: FlowPayload): Promise<void> {
    const flowUrl = process.env.POWER_AUTOMATE_FLOW_URL;
    if (!flowUrl) {
      this.logger.warn(
        "POWER_AUTOMATE_FLOW_URL is not set. Skipping automatic Excel update dispatch."
      );
      return;
    }

    const sharedKey = process.env.SECRET_FLOW_SHARED_KEY ?? "";
    const response = await fetch(flowUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-shared-key": sharedKey,
      },
      body: JSON.stringify(payload),
    });

    if (!response.ok) {
      const body = await response.text();
      throw new Error(`Power Automate call failed: ${response.status} ${body}`);
    }

    this.logger.debug(
      `Availability sync sent ${payload.records.length} row updates to Power Automate.`
    );
  }
}
