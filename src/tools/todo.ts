import { Client } from "@microsoft/microsoft-graph-client";
import { Tool } from "@modelcontextprotocol/sdk/types.js";

export const todoTools: Tool[] = [
  {
    name: "todo_list_lists",
    description: "List all To Do task lists",
    inputSchema: {
      type: "object",
      properties: {},
    },
  },
  {
    name: "todo_list_tasks",
    description: "List tasks in a specific To Do list",
    inputSchema: {
      type: "object",
      properties: {
        listId: {
          type: "string",
          description: "The ID of the task list (use todo_list_lists to get list IDs)",
        },
        includeCompleted: {
          type: "boolean",
          description: "Whether to include completed tasks (default: false)",
          default: false,
        },
      },
      required: ["listId"],
    },
  },
  {
    name: "todo_create_task",
    description: "Create a new task in a To Do list",
    inputSchema: {
      type: "object",
      properties: {
        listId: {
          type: "string",
          description: "The ID of the task list where the task will be created",
        },
        title: {
          type: "string",
          description: "Task title",
        },
        body: {
          type: "string",
          description: "Task description/notes (optional)",
        },
        dueDateTime: {
          type: "string",
          description: "Due date and time in ISO 8601 format (optional, e.g., 2024-01-15T09:00:00Z)",
        },
        reminderDateTime: {
          type: "string",
          description: "Reminder date and time in ISO 8601 format (optional)",
        },
        importance: {
          type: "string",
          enum: ["low", "normal", "high"],
          description: "Task importance level (default: normal)",
          default: "normal",
        },
      },
      required: ["listId", "title"],
    },
  },
  {
    name: "todo_update_task",
    description: "Update an existing task",
    inputSchema: {
      type: "object",
      properties: {
        listId: {
          type: "string",
          description: "The ID of the task list",
        },
        taskId: {
          type: "string",
          description: "The ID of the task to update",
        },
        title: {
          type: "string",
          description: "New task title",
        },
        body: {
          type: "string",
          description: "New task description/notes",
        },
        status: {
          type: "string",
          enum: ["notStarted", "inProgress", "completed"],
          description: "Task status",
        },
        importance: {
          type: "string",
          enum: ["low", "normal", "high"],
          description: "Task importance level",
        },
      },
      required: ["listId", "taskId"],
    },
  },
  {
    name: "todo_complete_task",
    description: "Mark a task as completed",
    inputSchema: {
      type: "object",
      properties: {
        listId: {
          type: "string",
          description: "The ID of the task list",
        },
        taskId: {
          type: "string",
          description: "The ID of the task to complete",
        },
      },
      required: ["listId", "taskId"],
    },
  },
  {
    name: "todo_delete_task",
    description: "Delete a task from a To Do list",
    inputSchema: {
      type: "object",
      properties: {
        listId: {
          type: "string",
          description: "The ID of the task list",
        },
        taskId: {
          type: "string",
          description: "The ID of the task to delete",
        },
      },
      required: ["listId", "taskId"],
    },
  },
  {
    name: "todo_create_list",
    description: "Create a new To Do task list",
    inputSchema: {
      type: "object",
      properties: {
        displayName: {
          type: "string",
          description: "Name of the new task list",
        },
      },
      required: ["displayName"],
    },
  },
];

export async function handleTodoTool(
  client: Client,
  toolName: string,
  args: any
) {
  switch (toolName) {
    case "todo_list_lists": {
      const lists = await client
        .api("/me/todo/lists")
        .select("id,displayName,isOwner,isShared")
        .get();

      const formatted = lists.value.map((list: any) => ({
        id: list.id,
        name: list.displayName,
        isOwner: list.isOwner,
        isShared: list.isShared,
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

    case "todo_list_tasks": {
      let query = client
        .api(`/me/todo/lists/${args.listId}/tasks`)
        .select(
          "id,title,body,status,importance,dueDateTime,reminderDateTime,createdDateTime,completedDateTime"
        );

      if (!args.includeCompleted) {
        query = query.filter("status ne 'completed'");
      }

      const tasks = await query.get();

      const formatted = tasks.value.map((task: any) => ({
        id: task.id,
        title: task.title,
        body: task.body?.content,
        status: task.status,
        importance: task.importance,
        dueDate: task.dueDateTime?.dateTime,
        reminderDate: task.reminderDateTime?.dateTime,
        createdDate: task.createdDateTime,
        completedDate: task.completedDateTime?.dateTime,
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

    case "todo_create_task": {
      const task: any = {
        title: args.title,
        importance: args.importance || "normal",
      };

      if (args.body) {
        task.body = {
          content: args.body,
          contentType: "text",
        };
      }

      if (args.dueDateTime) {
        task.dueDateTime = {
          dateTime: args.dueDateTime,
          timeZone: "UTC",
        };
      }

      if (args.reminderDateTime) {
        task.reminderDateTime = {
          dateTime: args.reminderDateTime,
          timeZone: "UTC",
        };
      }

      const createdTask = await client
        .api(`/me/todo/lists/${args.listId}/tasks`)
        .post(task);

      return {
        content: [
          {
            type: "text",
            text: `Task created successfully! ID: ${createdTask.id}\nTitle: ${createdTask.title}`,
          },
        ],
      };
    }

    case "todo_update_task": {
      const updateData: any = {};

      if (args.title) updateData.title = args.title;
      if (args.body) {
        updateData.body = { content: args.body, contentType: "text" };
      }
      if (args.status) updateData.status = args.status;
      if (args.importance) updateData.importance = args.importance;

      await client
        .api(`/me/todo/lists/${args.listId}/tasks/${args.taskId}`)
        .patch(updateData);

      return {
        content: [
          {
            type: "text",
            text: `Task ${args.taskId} updated successfully!`,
          },
        ],
      };
    }

    case "todo_complete_task": {
      await client
        .api(`/me/todo/lists/${args.listId}/tasks/${args.taskId}`)
        .patch({ status: "completed" });

      return {
        content: [
          {
            type: "text",
            text: `Task ${args.taskId} marked as completed!`,
          },
        ],
      };
    }

    case "todo_delete_task": {
      await client
        .api(`/me/todo/lists/${args.listId}/tasks/${args.taskId}`)
        .delete();

      return {
        content: [
          {
            type: "text",
            text: `Task ${args.taskId} deleted successfully!`,
          },
        ],
      };
    }

    case "todo_create_list": {
      const list = await client.api("/me/todo/lists").post({
        displayName: args.displayName,
      });

      return {
        content: [
          {
            type: "text",
            text: `Task list created successfully! ID: ${list.id}\nName: ${list.displayName}`,
          },
        ],
      };
    }

    default:
      throw new Error(`Unknown To Do tool: ${toolName}`);
  }
}
