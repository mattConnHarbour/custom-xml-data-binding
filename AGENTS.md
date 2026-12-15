# Integrate custom XML data binding

Use [main.js](main.js) as the reference for the data-binding flow. This demo uses the public browser API in SuperDoc 2.40.0. Keep your application's editor setup and UI.

## Identify the binding

- Start with a DOCX whose content controls are mapped to custom XML. The supplied checklist under [public](public/) is a working example.
- After SuperDoc's `onReady` event, use `activeEditor.doc`. Use the destination document's own XML part ID, namespace, and element names. The demo's `storeId` and namespace belong to the checklist fixture.
- Each control's binding identifies the XML part and an XPath. Controls pointing to the same XML node share a value. If your app creates the mappings itself, use `doc.contentControls.setBinding()` with the target control and its binding metadata.

## Update the document from your app

Copy the flow in `applyXml()` and the `applyShared` handler in [main.js](main.js):

1. Read the current part with `doc.customXml.parts.get({ target: { id } })`.
2. Parse the XML and change the mapped node's text. The demo uses namespace-aware lookup and `textContent` so special characters are escaped when serializing.
3. Write the serialized part with `doc.customXml.parts.patch({ target: { id }, content })`. Check the result.
4. Call `doc.contentControls.refreshBindings({ storeItemId: id })` to refresh matching controls. Check the result and read back the XML when your UI displays it.

## Reflect document edits in your app

With a prepared binding, editing a linked text control lets SuperDoc write the value back to the custom XML and refresh the other controls bound to it. The demo's `onEditorUpdate` handler schedules `readXml()` to mirror the stored value in the sidebar. Reuse that read-back pattern for UI state. The handler itself does not write the XML.

Check both directions on a representative document. Change one value through your app and confirm that only the controls bound to it update. Then edit one of those controls directly and confirm that the XML and the other controls reflect the change. This repo exercises plain text bindings in a single browser editor. Verify any other control types and collaboration separately.
