import { GoogleGenAI, Type, type Part } from '@google/genai';
import type { BookingCategory, BookingStatus } from '../src/types/logistics.ts';

const TRIAGE_MODELS = ['gemini-4-hydrogen', 'gemini-3.1-flash-lite'] as const;

export interface ExtractedBookingItem {
  category: BookingCategory;
  date: string;
  time_tz: string;
  route_location: string;
  provider_carrier: string;
  confirmation_number: string;
  cost: number;
  status: BookingStatus;
  action_notes: string;
}

export interface GeminiTriageOutput {
  trip_id: string;
  bookings: ExtractedBookingItem[];
  confirmation_reply: string;
}

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'GEMINI_API_KEY is not configured in the server environment. Set it in Settings > Secrets.'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

export async function analyzeExecutiveEmailWithGemini(input: {
  from: string;
  subject: string;
  body: string;
  nextTripId: string;
  existingTripsContext: string;
  mediaAttachments: { filename: string; mimeType: string; base64Data: string }[];
  calendarInvites: { filename: string; parsedSummary: string }[];
  allowEmptyForNonTravel?: boolean;
}): Promise<GeminiTriageOutput> {
  const ai = getGeminiClient();

  const calendarBlock =
    input.calendarInvites.length > 0
      ? `\nAttached Calendar Invites (.ics):\n${input.calendarInvites
          .map((c) => `--- ${c.filename} ---\n${c.parsedSummary}`)
          .join('\n\n')}\n`
      : '';

  const nonTravelRule = input.allowEmptyForNonTravel
    ? `\nRelevance Filter:\n- If this email is NOT a flight, hotel, ground transport, travel receipt, itinerary, or meeting/schedule request (for instance: unrelated newsletters, marketing, social notifications, or software receipts), return an empty "bookings": [] array and empty "confirmation_reply": "".\n`
    : '';

  const promptText = `You are an elite Executive Assistant AI managing the "Executive Travel & Logistics Hub" spreadsheet.
Analyze the forwarded email, any attached PDF receipts, any attached receipt/itinerary screenshot images, and any .ics calendar invites.
Break down EVERY distinct logistics item (Flight, Hotel, Ground transport, or Meeting) into structured booking rows for the spreadsheet.
${nonTravelRule}
Existing Trips in Hub:
${input.existingTripsContext || 'None yet'}

If this email updates or belongs to an existing Trip ID (same destination/dates), reuse that Trip ID. Otherwise use "${input.nextTripId}".

Status Rules:
- "Confirmed": Confirmed flight ticket, confirmed hotel reservation, or confirmed meeting/calendar invite.
- "Pending": Request waiting on confirmation/booking/upgrade (e.g., hotel bag drop request, chauffeur pending).
- "Urgent Change": Urgent schedule shift, flight change, cancellation, or checkout extension.

Return ONLY valid JSON matching the schema.

Email From: ${input.from}
Email Subject: ${input.subject}
Email Body:
${input.body.slice(0, 6000)}${calendarBlock}`;

  const parts: Part[] = [{ text: promptText }];

  for (const media of input.mediaAttachments) {
    parts.push({
      inlineData: {
        mimeType: media.mimeType,
        data: media.base64Data,
      },
    });
  }

  const errors: string[] = [];

  for (const model of TRIAGE_MODELS) {
    try {
      const response = await ai.models.generateContent({
        model,
        contents: [{ role: 'user', parts }],
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              trip_id: {
                type: Type.STRING,
                description: 'Trip identifier such as TRP-103 (or matching existing TRP-xxx)',
              },
              bookings: {
                type: Type.ARRAY,
                description: 'One row per Flight, Hotel, Ground, or Meeting item extracted',
                items: {
                  type: Type.OBJECT,
                  properties: {
                    category: {
                      type: Type.STRING,
                      description: 'Exactly one of: "Flight", "Hotel", "Ground", "Meeting"',
                    },
                    date: {
                      type: Type.STRING,
                      description: 'YYYY-MM-DD',
                    },
                    time_tz: {
                      type: Type.STRING,
                      description: 'Time and timezone, e.g. "02:15 IST - 08:40 GMT" or "15:00 GMT"',
                    },
                    route_location: {
                      type: Type.STRING,
                      description:
                        'Airport codes or venue/address, e.g. "CMB to LHR T5" or "The Savoy, London"',
                    },
                    provider_carrier: {
                      type: Type.STRING,
                      description: 'Airline + flight #, hotel name, ground provider, or meeting title',
                    },
                    confirmation_number: {
                      type: Type.STRING,
                      description: 'PNR, confirmation code, or "TBD"',
                    },
                    cost: {
                      type: Type.NUMBER,
                      description: 'Numeric USD amount (e.g. 3420.00, or 0 if no cost)',
                    },
                    status: {
                      type: Type.STRING,
                      description: 'Exactly one of: "Confirmed", "Pending", "Urgent Change"',
                    },
                    action_notes: {
                      type: Type.STRING,
                      description:
                        'Concise operational note (seat, ticket #, requested change, or next step)',
                    },
                  },
                  required: [
                    'category',
                    'date',
                    'time_tz',
                    'route_location',
                    'provider_carrier',
                    'confirmation_number',
                    'cost',
                    'status',
                    'action_notes',
                  ],
                },
              },
              confirmation_reply: {
                type: Type.STRING,
                description:
                  'Polite, crisp executive confirmation email summarizing every extracted booking row, confirmation #, cost, and next action',
              },
            },
            required: ['trip_id', 'bookings', 'confirmation_reply'],
          },
        },
      });

      const rawText = (response.text ?? '').trim();
      if (!rawText) {
        errors.push(`${model}: Empty response text`);
        continue;
      }

      const cleanJson = rawText
        .replace(/^```(?:json)?\s*/i, '')
        .replace(/\s*```$/i, '')
        .trim();
      const parsed = JSON.parse(cleanJson) as Partial<GeminiTriageOutput>;

      const normalizeCategory = (val: string | undefined): BookingCategory => {
        if (val === 'Flight' || val === 'Hotel' || val === 'Ground' || val === 'Meeting') {
          return val;
        }
        return 'Flight';
      };

      const normalizeStatus = (val: string | undefined): BookingStatus => {
        if (val === 'Confirmed' || val === 'Pending' || val === 'Urgent Change') {
          return val;
        }
        return 'Pending';
      };

      const bookings: ExtractedBookingItem[] = (parsed.bookings ?? []).map((b) => ({
        category: normalizeCategory(b.category),
        date: String(b.date || 'TBD'),
        time_tz: String(b.time_tz || 'TBD'),
        route_location: String(b.route_location || ''),
        provider_carrier: String(b.provider_carrier || ''),
        confirmation_number: String(b.confirmation_number || 'TBD'),
        cost: typeof b.cost === 'number' && Number.isFinite(b.cost) ? b.cost : 0,
        status: normalizeStatus(b.status),
        action_notes: String(b.action_notes || ''),
      }));

      if (bookings.length === 0 && !input.allowEmptyForNonTravel) {
        bookings.push({
          category: 'Meeting',
          date: 'TBD',
          time_tz: 'TBD',
          route_location: 'See email',
          provider_carrier: input.subject.slice(0, 60),
          confirmation_number: 'TBD',
          cost: 0,
          status: 'Pending',
          action_notes: 'Manual review required',
        });
      }

      return {
        trip_id: parsed.trip_id || input.nextTripId,
        bookings,
        confirmation_reply: parsed.confirmation_reply || '',
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      errors.push(`${model}: ${msg.slice(0, 180)}`);
    }
  }

  throw new Error(`Gemini multimodal analysis failed: ${errors.join(' | ')}`);
}
