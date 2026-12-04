# Modern My Tools Preferences and Quick Links

This SharePoint Framework 1.21.1 solution contains two web parts in one deployable package:

- **My Tools Preferences** lets users select and order tools.
- **My Tools Quick Links** displays eligible default tools and the signed-in user's selected tools on a homepage.

Both web parts use the same source and personalization lists. Quick Links reads preferences without modifying them.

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
- For Quick Links, the Preferences page URL

The source site URL defaults to the current SharePoint web.

Configure Quick Links to use the same source URL, list names, personalization field, and filtering settings as Preferences.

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

The generated single package is `sharepoint/solution/modern-tools-pref.sppkg` and contains both web parts.
