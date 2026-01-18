# MCP Planner Microsoft

MCP (Model Context Protocol) Server for Microsoft Planner integration. Enables AI assistants like Claude to manage Microsoft Planner tasks, plans, and buckets through natural language.

## Features

- **OAuth2 Authentication**: Secure login via Microsoft Device Code Flow
- **Plan Management**: Create, read, update, delete plans
- **Task Management**: Full CRUD operations on tasks with assignments, priorities, due dates
- **Bucket Management**: Organize tasks into buckets
- **Excel Import/Export**: Bulk operations via Excel files
- **Checklist & Labels**: Manage task details including checklists and labels

## Prerequisites

- Node.js 18+
- Azure AD App Registration with appropriate permissions

## Installation

```bash
npm install mcp-planner-microsoft
```

Or clone and build:

```bash
git clone https://github.com/yourusername/mcp-planner-microsoft.git
cd mcp-planner-microsoft
npm install
npm run build
```

## Azure AD Setup

1. Go to [Azure Portal](https://portal.azure.com) > App registrations
2. Click "New registration"
3. Name: `MCP Planner` (or your preferred name)
4. Supported account types: Choose based on your needs
5. Redirect URI: Leave empty (Device Code Flow doesn't require it)
6. Click "Register"

### API Permissions

Add the following Microsoft Graph permissions:

| Permission | Type | Description |
|------------|------|-------------|
| User.Read | Delegated | Read user profile |
| Tasks.Read | Delegated | Read Planner tasks |
| Tasks.ReadWrite | Delegated | Read/write Planner tasks |
| Group.Read.All | Delegated | Read groups (for plans) |
| Group.ReadWrite.All | Delegated | Read/write groups |

### Grant Admin Consent

If required by your organization, grant admin consent for the permissions.

## Configuration

Create a `.env` file or set environment variables:

```env
# Required
AZURE_CLIENT_ID=your-client-id-from-azure

# Optional
AZURE_TENANT_ID=your-tenant-id  # Defaults to 'common'
TOKEN_CACHE_PATH=./.msal-cache.json
LOG_LEVEL=info
```

## Usage with Claude Desktop

Add to your Claude Desktop configuration (`claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "planner": {
      "command": "npx",
      "args": ["mcp-planner-microsoft"],
      "env": {
        "AZURE_CLIENT_ID": "your-client-id"
      }
    }
  }
}
```

Or if installed locally:

```json
{
  "mcpServers": {
    "planner": {
      "command": "node",
      "args": ["path/to/mcp-planner-microsoft/dist/index.js"],
      "env": {
        "AZURE_CLIENT_ID": "your-client-id"
      }
    }
  }
}
```

## Available Tools (51 Total)

### Authentication (3 tools)

| Tool | Description |
|------|-------------|
| `planner_auth_login` | Login using Device Code Flow |
| `planner_auth_status` | Check authentication status |
| `planner_auth_logout` | Logout and clear tokens |

### Plans (10 tools)

| Tool | Description |
|------|-------------|
| `planner_list_plans` | List all accessible plans |
| `planner_get_plan` | Get plan details |
| `planner_create_plan` | Create a new plan |
| `planner_update_plan` | Update plan |
| `planner_delete_plan` | Delete plan |
| `planner_get_plan_details` | Get detailed plan info including labels |
| `planner_update_plan_details` | Update plan label categories |
| `planner_list_groups` | List Microsoft 365 groups |
| `planner_get_plan_progress` | Get progress statistics |
| `planner_list_group_members` | List group members for assignments |

### Tasks (11 tools)

| Tool | Description |
|------|-------------|
| `planner_list_tasks` | List tasks in a plan/bucket |
| `planner_get_task` | Get task details |
| `planner_create_task` | Create a new task |
| `planner_update_task` | Update task |
| `planner_delete_task` | Delete task |
| `planner_get_task_details` | Get detailed task info with checklist |
| `planner_update_task_details` | Update description and checklist |
| `planner_assign_task` | Assign task to user |
| `planner_unassign_task` | Remove user from task |
| `planner_complete_task` | Mark task as completed |
| `planner_get_my_tasks` | Get all tasks assigned to me |

### Buckets (6 tools)

| Tool | Description |
|------|-------------|
| `planner_list_buckets` | List buckets in a plan |
| `planner_get_bucket` | Get bucket details |
| `planner_create_bucket` | Create a new bucket |
| `planner_update_bucket` | Update bucket |
| `planner_delete_bucket` | Delete bucket |
| `planner_get_bucket_progress` | Get bucket progress stats |

### Checklists (4 tools)

| Tool | Description |
|------|-------------|
| `planner_add_checklist_item` | Add item to task checklist |
| `planner_update_checklist_item` | Update checklist item |
| `planner_delete_checklist_item` | Delete checklist item |
| `planner_list_checklist_items` | List all checklist items |

### Labels (5 tools)

| Tool | Description |
|------|-------------|
| `planner_get_plan_categories` | Get plan label definitions |
| `planner_update_plan_categories` | Update label names |
| `planner_set_task_labels` | Set labels on a task |
| `planner_add_task_label` | Add single label to task |
| `planner_remove_task_label` | Remove label from task |

### Analytics (4 tools)

| Tool | Description |
|------|-------------|
| `planner_get_overdue_tasks` | Get all overdue tasks |
| `planner_get_upcoming_tasks` | Get tasks due soon |
| `planner_get_tasks_by_priority` | Breakdown by priority |
| `planner_get_assignment_summary` | Assignment stats per user |

### Excel Import/Export (8 tools)

| Tool | Description |
|------|-------------|
| `planner_export_plan_to_excel` | Export complete plan to Excel |
| `planner_export_tasks_to_excel` | Export filtered tasks |
| `planner_export_my_tasks_to_excel` | Export my tasks |
| `planner_get_export_template` | Get import template |
| `planner_validate_import_file` | Validate before import |
| `planner_import_tasks_from_excel` | Import tasks from Excel |
| `planner_bulk_update_from_excel` | Bulk update from Excel |
| `planner_import_plan_structure` | Create plan from Excel |

## MCP Resources

The server also provides 3 MCP resources for Excel template schemas:

| Resource URI | Description |
|--------------|-------------|
| `planner://templates/tasks-import` | Schema for task import template |
| `planner://templates/plan-export` | Schema for plan export format |
| `planner://templates/bulk-update` | Schema for bulk update template |

## Development

```bash
# Install dependencies
npm install

# Build
npm run build

# Watch mode
npm run dev

# Type check
npm run typecheck

# Lint
npm run lint
```

See [CLAUDE.md](./CLAUDE.md) for architecture details and development guidance.

## License

MIT

## Contributing

Contributions are welcome! Please open an issue or submit a pull request.
