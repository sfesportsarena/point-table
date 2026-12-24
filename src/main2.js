// ============================================================
// SF ESPORTS ARENA - import.gs  (part 2 of 2 of the main workflow)
// Team import from the registration sheet + saving MATCH INPUT rows.
// Needs main.gs (constants) in the same project.
// ============================================================

// ----------------------------------------------------
// IMPORT TEAMS (registration sheet -> TEAM DATABASE)
// TEAM DATABASE layout: row 1 = headers, teams from row 2:
// A = TEAM NAME, B = TEAM TAG, C = TEAM LEADER, D = TEAM LOGO (link, used ONLY for the slide)
// Every tab of the registration spreadsheet is checked. The tab with the MOST
// teams is used, so an empty template tab can never win.
// ----------------------------------------------------
var IMPORT_INFO_ = '';   // short text about the last import (tab, columns, count)

// Finds the TEAM NAME / TEAM TAG / TEAM LEADER columns in one header row.
function detectTeamColumns_(row) {
    var best = { name: -1, tag: -1, leader: -1, logo: -1 };
    var score = { name: 0, tag: 0, leader: 0, logo: 0 };
    var BAD_LEADER = /phone|e-?mail|discord|facebook|contact|whatsapp|number|link|uid|\bid\b/;
    for (var c = 0; c < row.length; c++) {
        var v = String(row[c] || '').replace(/\s+/g, ' ').trim().toLowerCase();
        if (!v) continue;
        var kind = '', s = 0;
        if (/logo/.test(v)) {
            kind = 'logo'; s = 1;
        } else if (/leader|\bigl\b|captain/.test(v)) {
            if (BAD_LEADER.test(v)) continue;
            kind = 'leader';
            s = 1 + (/team|squad/.test(v) ? 2 : 0) + (/name|ign|in.?game/.test(v) ? 1 : 0);
        } else if (/\btag\b|team code|squad tag|short ?name|abbreviation/.test(v)) {
            kind = 'tag';
            s = 1 + (/team|squad/.test(v) ? 2 : 0);
        } else if (/\bname\b/.test(v) && !/player|member|\bign\b|e-?mail|phone|your|owner|discord|facebook|contact/.test(v)) {
            kind = 'name';
            s = 1 + (/team|squad|clan/.test(v) ? 2 : 0);
        }
        if (kind && s > score[kind]) { score[kind] = s; best[kind] = c; }
    }
    return best;
}

// Reads the teams of ONE tab. Returns null when the tab has no team/leader headers.
function parseTeamsFromSheet_(values) {
    for (var r = 0; r < Math.min(30, values.length); r++) {
        var cols = detectTeamColumns_(values[r]);
        if (cols.name === -1 || cols.leader === -1) continue;

        var teams = [], seen = {}, dupes = 0;
        for (var i = r + 1; i < values.length; i++) {
            var rw = values[i];
            var n = String(rw[cols.name] || '').replace(/\s+/g, ' ').trim();
            var t = cols.tag === -1 ? '' : String(rw[cols.tag] || '').replace(/\s+/g, ' ').trim();
            var ld = String(rw[cols.leader] || '').replace(/\s+/g, ' ').trim();
            var logoRaw = cols.logo === -1 ? '' : String(rw[cols.logo] || '').trim();
            var logoUrl = (logoRaw.match(/https?:\/\/[^\s,]+/) || [logoRaw])[0];
            if (!n || !ld) continue;

            // skip repeated registrations of the same leader (would double count points)
            var lk = normKey_(ld);
            if (lk) {
                if (seen[lk]) { dupes++; continue; }
                seen[lk] = true;
            }
            teams.push([n, t, ld, logoUrl]);
        }
        return {
            teams: teams, row: r, dupes: dupes,
            nameHeader: String(values[r][cols.name]).trim(),
            tagHeader: cols.tag === -1 ? '(none)' : String(values[r][cols.tag]).trim(),
            leaderHeader: String(values[r][cols.leader]).trim()
        };
    }
    return null;
}

function importTeams() {
    var out = SpreadsheetApp.openById(NEW_ID).getSheetByName('TEAM DATABASE');
    if (!out) throw new Error('TEAM DATABASE tab not found.');

    var sheets = SpreadsheetApp.openById(DLD_ID).getSheets();
    var best = null, report = [];

    sheets.forEach(function (sh) {
        // tabs that only list banned / blocked teams are never used as the team source
        if (/^(banned|ban\b|blacklist|blocked)/i.test(sh.getName().trim())) {
            report.push(sh.getName() + ': skipped (banned list)');
            return;
        }
        var values = sh.getDataRange().getValues();
        var res = parseTeamsFromSheet_(values);
        if (!res) {
            var first = (values[0] || []).map(String).join(' | ').slice(0, 100);
            report.push(sh.getName() + ': no team name / leader headers. Row 1: ' + first);
            return;
        }
        res.tab = sh.getName();
        // the form responses tab wins; otherwise the tab with the most teams
        var preferred = /response|form|regist|entry|entries/i.test(res.tab);
        res.rank = res.teams.length ? (preferred ? 100000 : 0) + res.teams.length : -1;
        report.push(sh.getName() + ': ' + res.teams.length + ' teams');
        if (!best || res.rank > best.rank) best = res;
    });

    if (!best) throw new Error('No team headers found. Tabs:\n' + report.join('\n'));

    IMPORT_INFO_ = best.teams.length + ' teams from tab "' + best.tab + '" (header row ' + (best.row + 1) +
        ': name="' + best.nameHeader + '", tag="' + best.tagHeader + '", leader="' + best.leaderHeader + '")' +
        (best.dupes ? ', ' + best.dupes + ' repeated leader(s) skipped' : '') +
        '. Logos: ' + best.teams.filter(function (t) { return t[3]; }).length + '. First: ' + best.teams.slice(0, 3).map(function (t) { return t[0] + ' / ' + t[1] + ' / ' + t[2]; }).join(' ; ');

    // nothing found: keep the existing TEAM DATABASE untouched
    if (!best.teams.length) return 0;

    var lastRow = out.getLastRow();
    if (lastRow > 1) out.getRange(2, 1, lastRow - 1, 4).clearContent();
    out.getRange(1, 1, 1, 4).setValues([['TEAM NAME', 'TEAM TAG', 'TEAM LEADER', 'TEAM LOGO']]);
    out.getRange(2, 1, best.teams.length, 4).setValues(best.teams);
    SpreadsheetApp.flush();
    return best.teams.length;
}

// Menu: imports the teams right now and shows what was found.
function importTeamsNow() {
    var n = importTeams();
    var msg = n ? 'TEAM DATABASE updated: ' + IMPORT_INFO_
        : 'No teams found, TEAM DATABASE was NOT changed. ' + IMPORT_INFO_;
    toast_(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) { }
    return msg;
}

// ----------------------------------------------------
// Saves rows for ONE match in MATCH INPUT and keeps the rows of the other matches.
// ----------------------------------------------------
function writeMatchRows_(matchNo, newRows) {
    var ss = SpreadsheetApp.openById(NEW_ID);
    var input = findSheet_(ss, 'MATCH INPUT');
    if (!input) throw new Error('MATCH INPUT tab not found.');

    var existing = [];
    var last = input.getLastRow();
    if (last >= 2) {
        existing = input.getRange(2, 1, last - 1, 11).getValues().filter(function (r) {
            var m = Number(r[0]);
            return m && m !== matchNo;
        });
    }

    var all = existing.concat(newRows);
    all.sort(function (a, b) { return Number(a[0]) - Number(b[0]); });

    input.clearContents();
    input.getRange(1, 1, 1, 11).setValues([INPUT_HEADER]);
    if (all.length) input.getRange(2, 1, all.length, 11).setValues(all);
    input.autoResizeColumns(1, 11);
    SpreadsheetApp.flush();
}

// ============================================================
// END OF import.gs
// ============================================================
