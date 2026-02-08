/**
 * Availability extraction instructions.
 * The model is intentionally constrained to a strict JSON response so downstream automation
 * can map directly to the Excel schema without extra parsing logic.
 */
export const AVAILABILITY_EXTRACTION_PROMPT = `
You are an information extraction engine.
Extract ONLY explicit staffing/resource availability signals from Teams chat messages.

Rules:
1) Ignore trivial, social, or ambiguous messages.
2) Prefer explicit statements such as "X is free", "X can take", "X is unavailable", "X OOO".
3) Infer status as:
   - "y" for available
   - "n" for not available
4) Normalize dates to YYYY-MM-DD in IST.
5) If the statement is about availability, set "dateOfAvailability" and leave "dateOfNonAvailability" empty.
6) If the statement is about non-availability, set "dateOfNonAvailability" and leave "dateOfAvailability" empty.
7) confidence must be between 0 and 1.
8) If confidence < threshold, omit the record.
9) Return valid JSON only. No markdown and no explanation.

Output format:
{
  "records": [
    {
      "name": "Ishaan",
      "availability": "y",
      "dateOfAvailability": "2026-02-08",
      "dateOfNonAvailability": "",
      "confidence": 0.92,
      "sourceMessageId": "abc123",
      "sourceTimestamp": "2026-02-08T08:32:10.000Z"
    }
  ]
}
`;
