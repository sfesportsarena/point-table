# SF Esports Arena — POINT TABLE

## Workflow

1. Upload Free Fire scoreboard screenshots into the configured Google Drive folders:
   - Match 1: `MATCH_FOLDER_IDS[0]`
   - Match 2: `MATCH_FOLDER_IDS[1]`
2. Gemini reads the screenshots and extracts only placement, player names, and each player's kills. OpenAI is the configured fallback when Gemini fails.
3. Extracted rows are written to `MATCH INPUT`.
4. The spreadsheet-side Apps Script matches the four player names against the leader names in `TEAM DATABASE`.
5. The spreadsheet-side code calculates placement points and kill points, flags unmatched/duplicate teams in `MATCH RESULTS`, and rebuilds `POINT TABLE`.
6. The final slide, PDF, and PNG are generated from the point table.

**AI does not assign teams or calculate points.** Team matching and all scoring remain in the spreadsheet code.

## Manual match scanning and final point-table action

Upload the four scoreboard screenshots for each match into its own Google Drive folder:
- Match 1: `1O_cKxZMLtP1TsqxqQCR7xSgQ3QaIzbL4`
- Match 2: `1Qje_D3VyE0MPzfVI8EMFI58lLkCNGnxs`

In the CONTROL tab:
1. Tick **Run Match 1 - Drive screenshots** to scan only the Match 1 folder. AI extracts the 12 team slots, player names and kills, then saves the extracted rows into the Match 1 section of `MATCH INPUT`.
2. Tick **Run Match 2 - Drive screenshots** to scan only the Match 2 folder. It saves into the Match 2 section and keeps Match 1 rows already saved for that same daily cycle.
3. Only when ready, tick **Build final point table from MATCH INPUT**. This is the only action that matches teams against `TEAM DATABASE`, calculates points, builds `MATCH RESULTS` and `POINT TABLE`, and updates the output files.

AI is used only for screenshot extraction. Team-leader identification and scoring remain spreadsheet-side. A match scan never creates or rebuilds the point table.

At the first successful match scan on a new script-local calendar day, the previous cycle's data rows are cleared from `MATCH INPUT`, `MATCH RESULTS`, and `POINT TABLE`. The second match scan that day preserves the first match's saved input. This prevents yesterday's results from mixing with today's cycle.

Automatic two-folder Drive polling is disabled. Run **Setup CONTROL sheet** once after deploying this update; it reinstalls the edit trigger and removes any old automatic Drive polling trigger. The **STOP SCANNING** checkbox still stops an active scan from starting further screenshot reads.

## Main spreadsheet tabs

- `CONTROL`: manual run controls and status.
- `TEAM DATABASE`: team name, tag, leader, and logo URL.
- `MATCH INPUT`: AI-extracted screenshot results; this is the input for scoring.
- `MATCH RESULTS`: matched team results and review flags.
- `POINT TABLE`: accumulated match points and ranking.
- `SETTINGS`: configurable kill-point value (defaults to 1 when no setting is present).

## Repository / deployment

- Repository: `sfesportsarena/point-table`
- Branch: `main`
- Apps Script source directory: `src/`
- Deployment: GitHub Actions → **Deploy to Google Apps Script**. The workflow is manual and requires typing `DEPLOY`; it syntax-checks the source and validates the original Apps Script project ID before pushing.


## CONTROL tab — separate match scanning

Run **Setup CONTROL sheet** from the spreadsheet menu once (or again after updating the script). It preserves existing controls and adds four checkbox actions:
- **Run Match 1 - Drive screenshots**: scans and processes only the Match 1 folder.
- **Run Match 2 - Drive screenshots**: scans and processes only the Match 2 folder.
- **Install 1-minute Drive auto-scan**: installs the recurring watcher for both folders.
- **Scan new Drive screenshots now**: checks both folders for new or edited images.

The Match 1 and Match 2 actions use the existing team-import workflow and save extracted rows to their respective match sections in `MATCH INPUT`. Existing CONTROL rows and results are not cleared.

## Stop scanning

The CONTROL tab includes a dedicated **STOP SCANNING** checkbox. Tick it to stop scheduling further screenshot reads and remove pending continuation triggers. If Gemini is already processing a screenshot, that one API request must return before the script can stop; completed screenshot results are retained. Untick the checkbox to allow new scans again. Direct screenshot upload/sidebar/web-app functionality has been removed; screenshots are processed from the configured Google Drive folders.
