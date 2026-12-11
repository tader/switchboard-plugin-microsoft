---
title: Own and shared files
services: [onedrive]
order: 20
---

# Own and shared files

`/me/drive` addresses your own drive. Microsoft Authentication connections with own-files access allow this route; all-files access also allows `/drives`, `/sites` and `/shares`. The plugin does not restrict every connection to listing only the own drive.

Discover shared files with `/me/drive/sharedWithMe()`. Use the shared entry's `remoteItem.parentReference.driveId` and `remoteItem.id` to address `/drives/{drive-id}/items/{driveItem-id}` and its children or content. Keep the drive and item IDs together; a shared item ID under `/me/drive/items` addresses the wrong drive and may fail. Shared file access requires the all-files access level and provider permission.

A configured access-boundary error is persistent. Ask the connection owner to select an allowed route or widen connection access and sharing permissions where supported. Retrying the same request does not change the boundary.
