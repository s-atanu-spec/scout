# Scout 0.6.2

An Excel add-in that watches a sheet during your shift. It claims eligible rows by writing your name in one column, then hands them to Dock through a private GitHub queue.

- **Engine + recipe.** The engine is this code. The **recipe** (fields, rules, alerts) is a JSON file in your private queue repo, edited in the **Recipe** tab. Changing a rule needs no rebuild.
- **Writes one cell only:** the Drafter column, after re-checking the row, then reads it back.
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
alerts/<workbook>/<row>.json manual rows that need quick action
status/dock.json             Dock's heartbeat (written by Dock)
```

Atanu Sarkar, made with Claude
