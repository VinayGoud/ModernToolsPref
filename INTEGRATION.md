# Homepage Quick Links integration

`ModernMyToolsQuickLinks` and `ModernMyToolsPreferences` are independent web parts in the same SPFx solution and deployment package. Configure Quick Links with the same source site, list names, personalization column, and filtering settings as Preferences.

## Shared data

- Master list: `MyTools` (configurable in this preferences web part)
- Personalization list: `UsersPersonalizedItems`
- Personalization field: `Tools`

## JSON contract

Store only the following structure in `UsersPersonalizedItems.Tools`:

```json
[
  { "itemId": 7, "isSelected": true, "order": 1 },
  { "itemId": 12, "isSelected": true, "order": 2 }
]
```

Do not copy titles, descriptions, icons, or links into this field.

## Quick Links behavior

1. Load and filter the master list using the existing `ToolsService` and `UserProfileService`.
2. Display eligible default tools first in `Sequence`, then item ID order.
3. Read the current user's record from `UsersPersonalizedItems` using `User`; an absent record is a valid empty selection.
4. Resolve saved non-default tool IDs against eligible master items and display them in saved order, up to the configured personalized-tool maximum.
5. Ignore hidden, expired, country-ineligible, duplicate, deleted, and unavailable item IDs.
6. Link Edit to the configured Preferences page URL. Quick Links does not add, remove, or reorder selections.
7. Fetch fresh data when the web part mounts. If personalization fails, show the error while keeping master-derived default tools visible.

Preferences updates only its configured `Tools` field and does not overwrite `QuickLinks` or other unrelated personalization columns.

Build and package both web parts together with `gulp bundle --ship` and `gulp package-solution --ship`; the package output is `sharepoint/solution/modern-tools-pref.sppkg`.
