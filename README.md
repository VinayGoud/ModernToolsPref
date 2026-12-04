# Modern My Tools Preferences

This SharePoint Framework 1.21.1 web part provides a personalization page for tools displayed by the `ModernMyToolsQuickLinks` web part.

## Backend setup

Create or use these lists in the configured source SharePoint site:

### MyTools

Required columns:

- Title (Single line of text)
- Link (Hyperlink)
- ToolIcon (Hyperlink)
- Description (Multiple lines of text)
- Sequence (Number)
- GoLocation (Single line of text)
- IsVisible (Yes/No)
- IsDefault (Yes/No)
- AlertStartDate (Date and Time)
- AlertEndDate (Date and Time)

### UsersPersonalizedItems

Required columns:

- Title (Single line of text)
- User (Single line of text)
- Tools (Multiple lines of plain text)
- QuickLinks (Multiple lines of plain text)

Configure a unique constraint for `User` if SharePoint list settings allow it. The web part re-reads the existing record after a unique-column conflict.

## Configuration

In the web part property pane, configure:

- Default, My Tools, and All Tools titles
- Master tools list name
- Personalization list name
- Personalization column name
- Source site URL
- Maximum personalized tools
- Country filtering
- Date filtering

The source site URL defaults to the current SharePoint web.

## Permissions

Users need read access to `MyTools` and read/write access to `UsersPersonalizedItems`. Newly created personalization items receive unique permissions with Contribute access for the current user. List-level or tenant policies can override item permissions.

## Development

```powershell
npm install
gulp clean
gulp build
gulp bundle --ship
gulp package-solution --ship
```

The generated package is written under `solution/`.
