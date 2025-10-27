import { Client } from "@microsoft/microsoft-graph-client";
import { Tool } from "@modelcontextprotocol/sdk/types.js";

export const calendarTools: Tool[] = [
  {
    name: "outlook_calendar_list_events",
    description: "List upcoming calendar events from Outlook",
    inputSchema: {
      type: "object",
      properties: {
        count: {
          type: "number",
          description: "Number of events to retrieve (default: 10, max: 50)",
          default: 10,
        },
        days: {
          type: "number",
          description: "Number of days ahead to look for events (default: 7)",
          default: 7,
        },
      },
    },
  },
  {
    name: "outlook_calendar_get_event",
    description: "Get detailed information about a specific calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the calendar event",
        },
      },
      required: ["eventId"],
    },
  },
  {
    name: "outlook_calendar_create_event",
    description: "Create a new calendar event in Outlook",
    inputSchema: {
      type: "object",
      properties: {
        subject: {
          type: "string",
          description: "Event title/subject",
        },
        startDateTime: {
          type: "string",
          description: "Start date and time in ISO 8601 format (e.g., 2024-01-15T09:00:00)",
        },
        endDateTime: {
          type: "string",
          description: "End date and time in ISO 8601 format",
        },
        timeZone: {
          type: "string",
          description: "Time zone (e.g., 'Pacific Standard Time', 'UTC'). Default: UTC",
          default: "UTC",
        },
        location: {
          type: "string",
          description: "Event location (optional)",
        },
        body: {
          type: "string",
          description: "Event description/body (optional)",
        },
        attendees: {
          type: "array",
          items: { type: "string" },
          description: "Array of attendee email addresses (optional)",
        },
        isOnlineMeeting: {
          type: "boolean",
          description: "Whether to create as an online meeting (Teams meeting). Default: false",
          default: false,
        },
      },
      required: ["subject", "startDateTime", "endDateTime"],
    },
  },
  {
    name: "outlook_calendar_update_event",
    description: "Update an existing calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to update",
        },
        subject: {
          type: "string",
          description: "New event title/subject",
        },
        startDateTime: {
          type: "string",
          description: "New start date and time in ISO 8601 format",
        },
        endDateTime: {
          type: "string",
          description: "New end date and time in ISO 8601 format",
        },
        location: {
          type: "string",
          description: "New event location",
        },
        body: {
          type: "string",
          description: "New event description/body",
        },
      },
      required: ["eventId"],
    },
  },
  {
    name: "outlook_calendar_delete_event",
    description: "Delete a calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to delete",
        },
      },
      required: ["eventId"],
    },
  },
];

export async function handleCalendarTool(
  client: Client,
  toolName: string,
  args: any
) {
  switch (toolName) {
    case "outlook_calendar_list_events": {
      const count = Math.min(args.count || 10, 50);
      const days = args.days || 7;

      const startDateTime = new Date().toISOString();
      const endDateTime = new Date(
        Date.now() + days * 24 * 60 * 60 * 1000
      ).toISOString();

      const events = await client
        .api("/me/calendar/calendarView")
        .query({
          startDateTime,
          endDateTime,
          $top: count,
          $orderby: "start/dateTime",
        })
        .select("id,subject,start,end,location,attendees,isOnlineMeeting,onlineMeetingUrl")
        .get();

      const formatted = events.value.map((event: any) => ({
        id: event.id,
        subject: event.subject,
        start: event.start?.dateTime,
        end: event.end?.dateTime,
        timeZone: event.start?.timeZone,
        location: event.location?.displayName,
        attendees: event.attendees?.map((a: any) => ({
          name: a.emailAddress?.name,
          email: a.emailAddress?.address,
          status: a.status?.response,
        })),
        isOnlineMeeting: event.isOnlineMeeting,
        meetingUrl: event.onlineMeetingUrl,
      }));

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(formatted, null, 2),
          },
        ],
      };
    }

    case "outlook_calendar_get_event": {
      const event = await client
        .api(`/me/calendar/events/${args.eventId}`)
        .select(
          "id,subject,start,end,location,body,attendees,organizer,isOnlineMeeting,onlineMeetingUrl"
        )
        .get();

      const formatted = {
        id: event.id,
        subject: event.subject,
        start: event.start?.dateTime,
        end: event.end?.dateTime,
        timeZone: event.start?.timeZone,
        location: event.location?.displayName,
        body: event.body?.content,
        organizer: {
          name: event.organizer?.emailAddress?.name,
          email: event.organizer?.emailAddress?.address,
        },
        attendees: event.attendees?.map((a: any) => ({
          name: a.emailAddress?.name,
          email: a.emailAddress?.address,
          status: a.status?.response,
        })),
        isOnlineMeeting: event.isOnlineMeeting,
        meetingUrl: event.onlineMeetingUrl,
      };

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(formatted, null, 2),
          },
        ],
      };
    }

    case "outlook_calendar_create_event": {
      const event: any = {
        subject: args.subject,
        start: {
          dateTime: args.startDateTime,
          timeZone: args.timeZone || "UTC",
        },
        end: {
          dateTime: args.endDateTime,
          timeZone: args.timeZone || "UTC",
        },
      };

      if (args.location) {
        event.location = { displayName: args.location };
      }

      if (args.body) {
        event.body = { contentType: "Text", content: args.body };
      }

      if (args.attendees && args.attendees.length > 0) {
        event.attendees = args.attendees.map((email: string) => ({
          emailAddress: { address: email },
          type: "required",
        }));
      }

      if (args.isOnlineMeeting) {
        event.isOnlineMeeting = true;
      }

      const createdEvent = await client.api("/me/calendar/events").post(event);

      return {
        content: [
          {
            type: "text",
            text: `Event created successfully! ID: ${createdEvent.id}\n${
              createdEvent.onlineMeetingUrl
                ? `Meeting URL: ${createdEvent.onlineMeetingUrl}`
                : ""
            }`,
          },
        ],
      };
    }

    case "outlook_calendar_update_event": {
      const updateData: any = {};

      if (args.subject) updateData.subject = args.subject;
      if (args.startDateTime) {
        updateData.start = { dateTime: args.startDateTime, timeZone: "UTC" };
      }
      if (args.endDateTime) {
        updateData.end = { dateTime: args.endDateTime, timeZone: "UTC" };
      }
      if (args.location) {
        updateData.location = { displayName: args.location };
      }
      if (args.body) {
        updateData.body = { contentType: "Text", content: args.body };
      }

      await client
        .api(`/me/calendar/events/${args.eventId}`)
        .patch(updateData);

      return {
        content: [
          {
            type: "text",
            text: `Event ${args.eventId} updated successfully!`,
          },
        ],
      };
    }

    case "outlook_calendar_delete_event": {
      await client.api(`/me/calendar/events/${args.eventId}`).delete();

      return {
        content: [
          {
            type: "text",
            text: `Event ${args.eventId} deleted successfully!`,
          },
        ],
      };
    }

    default:
      throw new Error(`Unknown calendar tool: ${toolName}`);
  }
}
