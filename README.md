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

## Automatic Drive monitoring

After deploying the repository to the original Apps Script project:

1. Open the POINT TABLE spreadsheet and reload it.
2. Open the **SF ESPORTS ARENA** menu.
3. Select **Install 1-minute Drive auto-scan** and approve the requested permissions.
4. The installed clock trigger checks both match folders once per minute.
5. When a screenshot is new or edited, the system re-reads every image in that match folder. This is intentional: it merges overlapping screenshots for a match rather than replacing results with a partial screenshot.
6. The file's Drive ID and last-updated timestamp are recorded only after its extracted rows have been saved to `MATCH INPUT`. An edit made while a job is running is picked up by a later scan.

Installation baselines the images already in the folders, so historical screenshots are not unexpectedly reprocessed. Use **Scan new Drive screenshots now** to manually check for changes after installation.

**Timing note:** Apps Script supports a one-minute recurring trigger, but Google does not guarantee that it will start within exactly 60 seconds of a Drive upload. Actual detection and processing can take longer depending on trigger scheduling, AI response time, and the number of screenshots.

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

## Direct screenshot upload

The spreadsheet menu includes **SF ESPORTS ARENA → Open direct screenshot upload panel**. Select one required screenshot and one optional second screenshot for each match, then tick that match's Process checkbox. The AI reads the selected images directly from the upload request (no manual Drive-folder upload), and the extracted placement/player/kills rows are saved to MATCH INPUT. After processing the required matches, click **Generate Final Point Table** to recalculate and update POINT TABLE, slide and PDF.

Direct upload replaces only the selected match's existing MATCH INPUT rows. Team matching and scoring remain spreadsheet-side. The Drive-folder workflow remains available as a separate backup. The upload panel is available as an Apps Script sidebar in the Sheets web interface and also has a `doGet()` entry point for a private web-app deployment. For phone-gallery uploads, deploy it as a web app with **Execute as: Me** and **Who has access: Only myself**, then open that deployment URL on the phone while signed into the same Google account. The native Sheets mobile app may not display Apps Script sidebars.
