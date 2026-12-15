# Custom XML data binding

A single-editor SuperDoc demo of two-way custom XML data binding for DOCX content controls. The synthetic audit checklist opens automatically and has 100 rows across five groups.

## Run locally

Use Node.js 20.19 or 22.12 and later.

```sh
npm ci
npm run dev
```

Open the local URL printed by Vite. For a static build, run `npm run build` and serve the generated `dist` directory.

## Try both directions

1. Change **Access status** in the sidebar and click **Apply changes**. All 20 Access rows update. Changing **Audit period** updates all 100 rows.
2. Edit a linked cell directly. SuperDoc writes its value back to custom XML and refreshes other cells bound to the same value.
3. Expand **Inspect stored XML** to see the custom XML part. You can edit the XML directly and click **Apply XML and refresh fields**.

The sidebar uses `doc.customXml.parts.patch()` and `doc.contentControls.refreshBindings()` to update the document. SuperDoc handles write-back when you edit a linked cell. The demo uses the published `superdoc@2.40.0` package.

See [AGENTS.md](AGENTS.md) for guidance on reusing the binding code in your app.
