---
title: Workbook locations
services: [excel]
order: 20
---

# Workbook locations

Use `/me/drive/items/{driveItem-id}/workbook` for workbooks in your own drive. For shared files, discover the file through OneDrive sharedWithMe and retain its remote drive and item IDs. Call `/drives/{drive-id}/items/{driveItem-id}/workbook/...`; an item ID alone does not identify its drive. Shared files require all-files connection access and provider permission.

A configured access-boundary error needs an allowed route or a connection-owner change to access/sharing permissions where supported. Retrying unchanged requests does not widen access.
