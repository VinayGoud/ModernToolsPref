# Homepage integration contract

The existing `ModernMyToolsQuickLinks` web part must read the same SharePoint lists used by `ModernMyToolsPreferences`.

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

## Homepage algorithm

1. Retrieve visible, country-eligible, and date-eligible items from `MyTools`.
2. Retrieve the current user's record from `UsersPersonalizedItems` using `User`.
3. Sort eligible mandatory tools by `Sequence`, then `ID`.
4. Display mandatory tools first.
5. Resolve personalized item IDs against the master list.
6. Exclude hidden, expired, country-ineligible, duplicate, and deleted item IDs.
7. Sort remaining selections by their `order` value.
8. Display up to the configured personalized-tool maximum after mandatory tools.
9. Display the Add More tile last when space allows.
10. Link Edit and Add More actions to the preferences web part page.

The homepage must preserve `QuickLinks` when updating preferences. It must never overwrite the `Tools` value when only changing other personalization data.
