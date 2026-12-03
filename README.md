# Scout 0.6.3 and Scribe 0.1

An Excel add-in that watches a sheet during your shift. It claims eligible rows by writing your name in one column, then hands them to Dock through a private GitHub queue.

- **Engine + recipe.** The engine is this code. The **recipe** (fields, rules, alerts) is a JSON file in your private queue repo, edited in the **Recipe** tab. Changing a rule needs no rebuild.
- **Writes two cells only:** the Drafter column when it claims a row, and "Yes" in the Done column after Scribe pasted that row's draft (only when the Drafter cell holds your name and Done is empty). Each write re-checks the row and reads it back.
- **Sends no names.** It sends only the fields the recipe lists: row, label, country, region, headline and links.
- **Network:** Microsoft's `office.js`, and `api.github.com` for your queue repo. Nothing else.

## Files
| File | Job |
|---|---|
| `recipe.js` | Rules engine and default recipe (pure logic) |
| `engine.js` | Shift loop: read, decide, claim, send, alerts, heartbeat, summary |
| `sheet.js` | All Excel calls |
| `queue.js` | All GitHub calls (one JSON file per event; duplicates refused) |
| `ui.js`, `index.html`, `style.css` | The pane: Shift, Recipe, Log |
| `manifest.xml` | Upload this in Excel: Home › Add-ins › More Add-ins › My Add-ins › Upload My Add-in |

## Queue layout (private repo)
```
recipes/<slug>.json          the recipe Scout and Dock share
events/<workbook>/<row>.json one per claimed row
notices/<workbook>/<row>-<kind>.json  update / manual rows, and new links on rows already sent
status/scout.json            counts for Dock's top strip (numbers only)
status/dock.json             Dock's heartbeat (written by Dock)
approved/<shift>/<file>.json drafts approved in Dock (written by Dock)
pasted/<shift>/<file>.json   pasted into the shift doc (written by Scribe; Scout then writes Yes)
```

Atanu Sarkar, made with Claude

## Scribe 0.1 (Word add-in, folder `scribe/`)
Pastes the drafts approved in Dock into the shift document, at the end, one blank line apart, in approval order. Only the draft lines go in: label (if not Normal), #row, Title, Description, links. It remembers inside the document what it pasted, so nothing is pasted twice, and leaves a `pasted/` mark for Dock and Scout.
Upload `scribe/manifest.xml` in Word on the web: Home › Add-ins › More Add-ins › My Add-ins › Upload My Add-in.
