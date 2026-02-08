# Availability Auto-Sync Implementation Review

This document is the exact audit log of what was implemented for your requirement:

- Channel scope: `xyz`
- Time window: `06:00` to `20:00` IST
- Confidence threshold: `>= 0.67`
- Output schema: `name`, `availability(y/n)`, `date of availability`, `date of non-availability`
- Behavior: fully automatic (runs on incoming channel messages)

## What Was Implemented

1. Added automatic availability extraction pipeline that runs on each incoming message.
2. Added IST-window filtering and channel filtering.
3. Added non-trivial message pre-filtering.
4. Added LLM extraction with strict JSON output expectations.
5. Added dedupe logic using `name + date`.
6. Added outbound webhook call to Power Automate for Excel updates.
7. Added required environment variables and runtime injection in toolkit yaml files.
8. Added inline comments in new/modified code for manual review.

## File-By-File Code Change Log

### 1) `src/automation/availabilityPrompt.ts`
Added:
- `AVAILABILITY_EXTRACTION_PROMPT`

Purpose:
- Defines strict extraction rules and required JSON output shape.
- Keeps model output machine-readable for downstream flow processing.

---

### 2) `src/automation/availabilitySync.ts`
Added:
- `AvailabilitySyncService` class
- Extraction record interfaces
- Flow payload interfaces
- IST time-window logic
- Non-trivial heuristic filter
- Message fingerprint dedupe for repeated runs
- Name+date merge logic
- Power Automate webhook dispatch (`POWER_AUTOMATE_FLOW_URL`)

Purpose:
- End-to-end automation engine for daily availability sync to Excel via Power Automate.

Main blocks to review:
1. `processIncomingMessage(...)`
2. `isNonTrivialCandidate(...)`
3. `getIstWindowUtc(...)`
4. `extractAvailabilityRecords(...)`
5. `mergeByNameAndDate(...)`
6. `sendToPowerAutomate(...)`

---

### 3) `src/index.ts`
Modified:
- Imported and initialized `AvailabilitySyncService`.
- Called automation service after messages are persisted:
  - after `await context.memory.addMessages(trackedMessages);`

Purpose:
- Makes the feature fully automatic without manual command trigger.

---

### 4) `src/storage/types.ts`
Modified `MessageRecordExtension`:
- Added `channel_name?: string`
- Added `conversation_type?: string`

Purpose:
- Stores channel/conversation metadata for automation filters and traceability.

---

### 5) `src/utils/utils.ts`
Modified `createMessageRecords(...)`:
- Captures and writes `conversation_type` and `channel_name` metadata.

Purpose:
- Persists message metadata required by channel-specific automation behavior.

---

### 6) `m365agents.local.yml`
Modified local runtime env generation:
- Added `POWER_AUTOMATE_FLOW_URL`
- Added `SECRET_FLOW_SHARED_KEY`

Purpose:
- Ensures local debug runtime receives Power Automate settings.

---

### 7) `m365agents.playground.yml`
Modified playground runtime env generation:
- Added `POWER_AUTOMATE_FLOW_URL`
- Added `SECRET_FLOW_SHARED_KEY`

Purpose:
- Keeps playground runtime behavior aligned with local runtime.

---

### 8) `env/.env.local.user`
Added placeholders:
- `POWER_AUTOMATE_FLOW_URL=`
- `SECRET_FLOW_SHARED_KEY=`

Purpose:
- Local secret configuration for flow dispatch.

---

### 9) `env/.env.dev.user`
Added placeholders:
- `POWER_AUTOMATE_FLOW_URL=`
- `SECRET_FLOW_SHARED_KEY=`

Purpose:
- Dev environment secret configuration for flow dispatch.

---

### 10) `env/.env.playground.user`
Added placeholders:
- `POWER_AUTOMATE_FLOW_URL=`
- `SECRET_FLOW_SHARED_KEY=`

Purpose:
- Playground secret configuration for flow dispatch.

## Setup Steps To Run End-to-End

1. Use Node.js `20.x` or `22.x` (recommended by project).  
2. Fill required env values:
   - `env/.env.local.user`
   - Set:
     - `SECRET_AZURE_OPENAI_API_KEY`
     - `AZURE_OPENAI_ENDPOINT`
     - `AZURE_OPENAI_DEPLOYMENT_NAME`
     - `POWER_AUTOMATE_FLOW_URL`
     - `SECRET_FLOW_SHARED_KEY` (optional but recommended)
3. Create a Power Automate flow:
   - Trigger: **When an HTTP request is received**
   - Parse JSON body (schema below)
   - For each `records[]`, upsert row in Excel table using key: `name + (date of availability OR date of non-availability)`
   - If `x-shared-key` header is used, validate it before processing
4. Ensure your Excel file has a table with columns exactly:
   - `name`
   - `availability(y/n)`
   - `date of availability`
   - `date of non-availability`
5. Provision and run from Teams Toolkit:
   - Provision local resources (includes Entra app + bot registration in local yaml)
   - Start local debug
6. Add bot to Teams channel `xyz`.
7. Send messages such as:
   - `Ishaan is free to take the meet tomorrow`
   - `Ravi is not available tomorrow`
8. Check Power Automate run history and Excel updates.

## Expected Payload Sent To Power Automate

```json
{
  "channelName": "xyz",
  "windowStartIst": "2026-02-08T06:00:00.000+05:30",
  "windowEndIst": "2026-02-08T20:00:00.000+05:30",
  "generatedAt": "2026-02-08T16:31:20.000Z",
  "dedupeKey": "name+date",
  "records": [
    {
      "name": "Ishaan",
      "availability(y/n)": "y",
      "date of availability": "2026-02-09",
      "date of non-availability": "",
      "confidence": 0.91,
      "sourceMessageId": "1678901234567",
      "sourceTimestamp": "2026-02-08T07:42:10.000Z"
    }
  ]
}
```

## Validation Performed

1. Installed dependencies with `npm install --ignore-scripts`.
2. Type/build validation passed with `npm run build`.

Note:
- A normal `npm install` failed in this environment due native build requirements of `better-sqlite3` on Node `24.x` + missing Visual Studio C++ tools.
- Using Node `20/22` is the correct path for this project template.
