// ============================================================
// SF ESPORTS ARENA — helpers2.gs (points + point table)
// Points, point table, slide (with team logos), PDF export, one-click button.
// Needs helpers.gs (file 1) and main.gs to be in the project.
// BUTTON FUNCTION: processFinalPointTable
// ============================================================

// ---------- TEAM NAME FITTING (slide) ----------
// A long team name first gets a slightly smaller font. If it still does not fit on ONE line,
// the TEAM TAG is shown instead (so names never wrap or overlap the next row).
var TEAM_WIDTH_FACTOR = 1.05;     // safety multiplier on the estimated text width. Raise (1.15) if names still touch the edge, lower (0.95) if tags show too often
var TEAM_BOX_PADDING_PT = 14;     // space kept free inside the box (left + right)
var TEAM_MIN_FONT_RATIO = 0.75;   // smallest font = 75% of your original font size
var TEAM_MIN_FONT_PT = 8;         // but never smaller than this

// ---------- SETTINGS / POINTS ----------

function findSheet_(ss, startsWith) {
    var want = startsWith.toLowerCase();
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
        if (sheets[i].getName().toLowerCase().indexOf(want) === 0) return sheets[i];
    }
    return null;
}

function getKillPoint_(ss) {
    var killPoint = 1;
    var settings = ss.getSheetByName('SETTINGS');
    if (settings) {
        var settingData = settings.getDataRange().getValues();
        for (var s = 0; s < settingData.length; s++) {
            var label = String(settingData[s][0] || '').trim().toLowerCase();
            var value = settingData[s][1];
            if (label.indexOf('kill') !== -1 && value !== '' && !isNaN(Number(value))) {
                killPoint = Number(value);
                break;
            }
        }
    }
    return killPoint;
}

// Standard Free Fire placement points. If main.gs defines PLACEMENT_POINTS
// (array or object) with valid numbers, that is used instead.
function placementPointsFor_(place) {
    var standard = [12, 9, 8, 7, 6, 5, 4, 3, 2, 1, 0, 0];
    var list = standard;
    if (typeof PLACEMENT_POINTS !== 'undefined' && PLACEMENT_POINTS) list = PLACEMENT_POINTS;
    var v = Array.isArray(list) ? list[place - 1] : list[place];
    if (v === undefined || v === null || v === '' || isNaN(Number(v))) v = standard[place - 1];
    return Number(v) || 0;
}

// Always use the main spreadsheet (the same one main.gs writes to).
function getSpreadsheet_() {
    if (typeof NEW_ID !== 'undefined' && NEW_ID) return SpreadsheetApp.openById(NEW_ID);
    return SpreadsheetApp.getActiveSpreadsheet();
}

// Reads MATCH INPUT, matches each row to a team, writes MATCH RESULTS.
// Result row layout:
// [0 match, 1 place, 2 team, 3 tag, 4 leader, 5 team kills, 6 placement pts, 7 total pts, 8 status]
function calculatePointsFromInput(ss) {
    if (!ss) ss = getSpreadsheet_();
    var inputSheet = findSheet_(ss, 'MATCH INPUT');
    var teamSheet = ss.getSheetByName('TEAM DATABASE');
    if (!inputSheet) throw new Error('MATCH INPUT tab not found.');
    if (!teamSheet) throw new Error('TEAM DATABASE tab not found.');

    var teamData = teamSheet.getDataRange().getValues();
    var leaders = [];
    for (var i = 1; i < teamData.length; i++) {
        var tName = String(teamData[i][0] || '').trim();
        var tTag = String(teamData[i][1] || '').trim();
        var leader = String(teamData[i][2] || '').trim();
        var key = normKey_(leader);
        if (!tName || !key) continue;
        leaders.push({ key: key, name: tName, tag: tTag, leader: leader });
    }
    if (!leaders.length) throw new Error('TEAM DATABASE has no teams with leaders.');

    var killPoint = getKillPoint_(ss);
    var data = inputSheet.getDataRange().getValues();
    var seen = {};
    var out = [];

    for (var r = 1; r < data.length; r++) {
        var d = data[r];
        var matchNo = Number(d[0]);
        var place = Number(d[1]);
        if (!matchNo || !place) continue;

        var names = [d[2], d[4], d[6], d[8]].map(function (n) { return String(n || '').trim(); });
        if (names.every(function (n) { return n === ''; })) continue;

        var kills = (Number(d[3]) || 0) + (Number(d[5]) || 0) + (Number(d[7]) || 0) + (Number(d[9]) || 0);
        var pp = placementPointsFor_(place);
        var total = pp + kills * killPoint;

        var team = matchTeamForRow_(names, leaders);
        if (!team) {
            out.push([matchNo, place, 'UNMATCHED', '', '', kills, pp, 0,
                'UNMATCHED: no team leader found in: ' + names.join(' / ')]);
            continue;
        }

        var seenKey = matchNo + '|' + team.key;
        if (seen[seenKey]) {
            out.push([matchNo, place, team.name, team.tag, team.leader, kills, pp, 0,
                'DUPLICATE: ' + team.name + ' already counted in match ' + matchNo + ' (fix MATCH INPUT)']);
            continue;
        }
        seen[seenKey] = true;

        out.push([matchNo, place, team.name, team.tag, team.leader, kills, pp, total, 'OK']);
    }

    // write MATCH RESULTS
    var resSheet = findSheet_(ss, 'MATCH RESU');
    if (!resSheet) resSheet = ss.insertSheet('MATCH RESULTS');
    resSheet.clear();
    resSheet.getRange(1, 1, 1, 9).setValues([[
        'MATCH', 'PLACE', 'TEAM', 'TAG', 'LEADER', 'TEAM KILLS', 'PLACEMENT PTS', 'TOTAL PTS', 'STATUS'
    ]]).setFontWeight('bold');

    if (out.length) {
        resSheet.getRange(2, 1, out.length, 9).setValues(out);
        var rowBackgrounds = out.map(function (row) {
            var color = row[8] !== 'OK' ? '#f4b6b6' : '#ffffff';
            return [color, color, color, color, color, color, color, color, color];
        });
        resSheet.getRange(2, 1, out.length, 9).setBackgrounds(rowBackgrounds);
    }
    resSheet.autoResizeColumns(1, 9);

    return out;
}

// ---------- POINT TABLE ----------

function buildPointTable(resultRows, ss) {
    if (!resultRows || !resultRows.length) {
        throw new Error('buildPointTable needs resultRows. Run processFinalPointTable instead of running this directly.');
    }

    if (!ss) ss = getSpreadsheet_();
    var teamSheet = ss.getSheetByName('TEAM DATABASE');
    var out = ss.getSheetByName('POINT TABLE');
    if (!teamSheet || !out) throw new Error('TEAM DATABASE or POINT TABLE missing.');

    var teamData = teamSheet.getDataRange().getValues();
    var teams = {};
    for (var i = 1; i < teamData.length; i++) {
        var tName = String(teamData[i][0] || '').trim();
        var tTag = String(teamData[i][1] || '').trim();
        var leader = String(teamData[i][2] || '').trim();
        if (!tName || !leader) continue;
        teams[normKey_(leader)] = { name: tName, tag: tTag, match1: 0, match2: 0, kills: 0, total: 0 };
    }

    // resultRows layout: [match, place, team, tag, leader(4), kills(5), placementPts, total(7), status]
    for (var r = 0; r < resultRows.length; r++) {
        var row = resultRows[r];
        if (row[8] !== undefined && row[8] !== 'OK') continue; // skip DUPLICATE / UNMATCHED rows
        var match = Number(row[0]);
        var rowKey = normKey_(row[4]);
        var kills = Number(row[5]) || 0;
        var total = Number(row[7]) || 0;

        if (!teams[rowKey]) continue;
        teams[rowKey].kills += kills;
        teams[rowKey].total += total;
        if (match === 1) teams[rowKey].match1 += total;
        else if (match === 2) teams[rowKey].match2 += total;
    }

    var table = [];
    Object.keys(teams).forEach(function (k) {
        var t = teams[k];
        table.push([t.name, t.tag, t.match1, t.match2, t.kills, t.total]);
    });

    table.sort(function (a, b) {
        if (b[5] !== a[5]) return b[5] - a[5];
        return b[4] - a[4];
    });

    out.clearContents();
    out.getRange(1, 1, 1, 7).setValues([[
        'RANK', 'TEAM', 'TEAM TAG', 'MATCH 1', 'MATCH 2', 'TOTAL KILLS', 'TOTAL POINTS'
    ]]);

    var finalRows = [];
    for (var j = 0; j < table.length; j++) {
        finalRows.push([j + 1, table[j][0], table[j][1], table[j][2], table[j][3], table[j][4], table[j][5]]);
    }

    if (finalRows.length > 0) {
        out.getRange(2, 1, finalRows.length, 7).setValues(finalRows);
    }
    out.autoResizeColumns(1, 7);
}

// ============================================================
// END OF helpers2.gs  (points + point table)  - the next file is slides.gs
// ============================================================
