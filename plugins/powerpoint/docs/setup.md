---
title: PowerPoint
services: [powerpoint]
order: 20
---

# PowerPoint

Install Microsoft and Microsoft Authentication and connect it using the shared Teams web sign-in. Add a PowerPoint connection, choose **Use a browser account**, and select the same source used by the other Microsoft services. You can also select a source explicitly shared by a direct peer. Existing credentials renew over HTTP while the authentication device is offline.

Choose read access, edit access to your own drive, or edit access to all files you can access (including SharePoint). Read the file first to obtain its current version and editable element IDs. Submit an edit batch with that version; stale versions and locked files fail without overwriting. Creation supports simple files and existing templates. Data operations use Graph and server-side Open XML processing, with no live Office or browser session.

Switchboard lets the isolated Microsoft adapter process file contents up to 25 MiB. Downloads can follow approved Microsoft file links without sending your account token. Uploads require edit access and a write request.

See the API reference for request schemas and examples. Full limits and operation details are in the Microsoft helper documentation: [Office content adapter](https://github.com/tader/switchboard-plugin-microsoft/blob/main/plugins/microsoft/content/README.md).

For shared files, retain the actual drive and item IDs and use `/presentations/{drive}/{item}`. Shared content requires all-files access and provider permission; an item ID alone does not select the owning drive. A configured access-boundary error needs an allowed route or a connection-owner change to access/sharing permissions where supported, rather than a retry.

Reads expose text shapes, tables and notes rather than rendered slides. Text shapes with text bodies and notes with body placeholders report `editable: true`. Tables report `editable: false` at shape level but expose cell IDs usable with `setCellText`. Non-table graphic frames, including SmartArt, report `type: "unsupported"`; other artwork can be omitted from this text view. Unsupported graphics cannot be edited.
