// ============================================================
// SF ESPORTS ARENA - slides.gs
// Slide update (team names, logos), PDF + PNG export, status text, one-click button.
// BUTTON FUNCTION: processFinalPointTable
// Needs main.gs, helpers.gs and helpers2.gs in the same project.
// ============================================================

// ---------- SLIDES ----------

// Estimated width of a text in "em" (1 em = the font size). Capital letters and
// digits are wide, small letters narrower, I / 1 / dots narrow, W / M very wide.
function textWidthEm_(s) {
    var w = 0;
    s = String(s || '');
    for (var i = 0; i < s.length; i++) {
        var ch = s.charAt(i);
        if (ch === ' ') w += 0.30;
        else if (/[WM]/.test(ch)) w += 0.95;
        else if (/[IJl1.,'!|:;]/.test(ch)) w += 0.30;
        else if (/[A-Z0-9]/.test(ch)) w += 0.70;
        else if (/[a-z]/.test(ch)) w += 0.56;
        else w += 0.65;
    }
    return w;
}

function textWidthPt_(s, fontSize) {
    return textWidthEm_(s) * fontSize * TEAM_WIDTH_FACTOR;
}

// Returns the font size at which the text fits ONE line (never above base),
// or 0 when it would need a font smaller than minSize.
function fitSize_(s, base, minSize, avail) {
    var w = textWidthPt_(s, base);
    if (w <= avail) return base;
    var size = base * avail / w;
    return size >= minSize ? size : 0;
}

// Last resort (no tag available): cut whole words, then letters, until it fits at minSize.
function shortenToFit_(s, minSize, avail) {
    var words = String(s || '').trim().split(/\s+/);
    while (words.length > 1 && textWidthPt_(words.join(' '), minSize) > avail) words.pop();
    var r = words.join(' ');
    while (r.length > 1 && textWidthPt_(r, minSize) > avail) r = r.slice(0, -1);
    return r;
}

// Keeps whole words from the start until the limit is reached.
// (kept for compatibility, not used by the fitting any more)
function shortenTeamName_(name, maxChars) {
    var limit = maxChars || 40;
    var s = String(name || '').trim();
    if (s.length <= limit) return s;

    var words = s.split(/\s+/);
    var out = '';
    for (var i = 0; i < words.length; i++) {
        var next = out ? out + ' ' + words[i] : words[i];
        if (next.length > limit) break;
        out = next;
    }
    if (!out) out = s.substring(0, limit);
    return out;
}

// The original font size of a slide box is saved the first time, so repeated runs
// do not keep shrinking it. (Cleared by resetTeamFontSizes.)
function baseFontSizeFor_(shape, key) {
    var props = PropertiesService.getScriptProperties();
    var pk = 'SFPT_BASE_' + key;
    var saved = Number(props.getProperty(pk));
    if (saved > 0) return saved;

    var size = 0;
    try { size = Number(shape.getText().getTextStyle().getFontSize()); } catch (e) { }
    if (!(size > 0)) size = 14;
    props.setProperty(pk, String(size));
    return size;
}

// Puts a team name in the box on ONE line:
// 1) normal font if it fits, 2) a slightly smaller font, 3) the TEAM TAG if the name is still too long.
function fitTextIntoShape_(shape, text, key, altText) {
    var base = baseFontSizeFor_(shape, key);
    var textRange = shape.getText();
    var out = String(text || '').trim();

    if (!out) {
        textRange.setText('');
        return;
    }

    var avail = Math.max(10, shape.getWidth() - TEAM_BOX_PADDING_PT);
    var minSize = Math.min(base, Math.max(TEAM_MIN_FONT_PT, base * TEAM_MIN_FONT_RATIO));

    var size = fitSize_(out, base, minSize, avail);

    if (!size) {
        var alt = String(altText || '').trim();
        if (alt) {
            out = alt; // name too long: use the team tag
            size = fitSize_(out, base, minSize, avail);
        }
        if (!size) {
            out = shortenToFit_(out, minSize, avail);
            size = fitSize_(out, base, minSize, avail) || minSize;
        }
    }

    size = Math.max(minSize, Math.min(base, Math.floor(size * 2) / 2));

    textRange.setText(out);
    textRange.getTextStyle().setFontSize(size);
}

// Run this if you change the font size of the team boxes in the slide design.
function resetTeamFontSizes() {
    var props = PropertiesService.getScriptProperties();
    Object.keys(props.getProperties()).forEach(function (k) {
        if (k.indexOf('SFPT_BASE_') === 0) props.deleteProperty(k);
    });
    Logger.log('Saved slide font sizes cleared.');
}

function collectSlideShapes_(elements, output) {
    elements.forEach(function (element) {
        var type = element.getPageElementType();
        if (type === SlidesApp.PageElementType.GROUP) {
            collectSlideShapes_(element.asGroup().getChildren(), output);
        } else if (type === SlidesApp.PageElementType.SHAPE) {
            output.push(element.asShape());
        }
    });
}

// ---------- LOGOS (slide only, never used in calculations) ----------

var LOGO_INFO_ = '';

function logoIdFromUrl_(url) {
    var s = String(url || '');
    var m = s.match(/[?&]id=([\w-]{10,})/) || s.match(/\/d\/([\w-]{10,})/) || s.match(/^([\w-]{25,})$/);
    return m ? m[1] : '';
}

// "team name|team tag" -> logo link, read from TEAM DATABASE column D. Only reads, never writes.
function getLogoMap_(ss) {
    var map = {};
    var sh = ss.getSheetByName('TEAM DATABASE');
    if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 4) return map;
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
    vals.forEach(function (r) {
        var name = String(r[0] || '').trim();
        var logo = String(r[3] || '').trim();
        if (name && logo) map[normKey_(name) + '|' + normKey_(r[1])] = logo;
    });
    return map;
}

function getLogoBlob_(link) {
    var id = logoIdFromUrl_(link);
    if (!id) throw new Error('no Drive link');
    var file = DriveApp.getFileById(id);
    var blob = file.getBlob();
    var type = String(blob.getContentType() || '');
    if (type.indexOf('image/') !== 0) throw new Error('not an image');
    return blob;
}

// Returns { img, blob }. blob is the version Slides accepted.
function insertLogoImage_(slide, blob) {
    try {
        return { img: slide.insertImage(blob), blob: blob };
    } catch (e) {
        // formats Slides does not accept (for example webp): convert and try again
        var png = blob.getAs('image/png');
        return { img: slide.insertImage(png), blob: png };
    }
}

// Logos whose shape is close to the box shape FILL the whole box (the edges are cropped
// a little, nothing is stretched). Very wide or very tall logos are fitted INSIDE the box
// without cropping so no text is cut off.
// 1.35 = allowed difference between logo shape and box shape. Use 99 to always fill the box,
// or 1 to always fit inside it.
var LOGO_MAX_CROP = 1.35;

function fitLogoIntoBox_(slide, box, blob) {
    var ins = insertLogoImage_(slide, blob);
    var img = ins.img;
    var bw = box.getWidth(), bh = box.getHeight();
    var bl = box.getLeft(), bt = box.getTop();
    var iw = img.getWidth(), ih = img.getHeight();
    var rel = (iw / ih) / (bw / bh);   // 1 = same shape as the box

    if (rel <= LOGO_MAX_CROP && rel >= 1 / LOGO_MAX_CROP) {
        try {
            img.setWidth(bw);
            img.setHeight(bh);
            img.setLeft(bl);
            img.setTop(bt);
            img = img.replace(ins.blob, true);   // same size, picture centered and cropped to fill
            img.setLeft(bl);
            img.setTop(bt);
            return img;
        } catch (e) {
            // fall through: fit inside the box
        }
    }

    var sc = Math.min(bw / iw, bh / ih);
    var nw = iw * sc, nh = ih * sc;
    img.setWidth(nw);
    img.setHeight(nh);
    img.setLeft(bl + (bw - nw) / 2);
    img.setTop(bt + (bh - nh) / 2);
    return img;
}

// Puts each team logo on top of its [k] box (same size for every team, never stretched).
// A problem with a logo never stops the point table; it is only reported in the status text.
function placeLogos_(slide, shapes, rows, ss) {
    var prefix = 'SFPT_LOGO_';
    // logo boxes: the text [k] (also still accepts {{LOGO}} or LOGO)
    var token = /^\s*(\[\s*k\s*\]|[{}\[\]<>#_-]*logo[{}\[\]<>#_-]*)\s*$/i;

    var boxes = shapes.filter(function (s) { return String(s.getTitle() || '').indexOf(prefix) === 0; });
    if (!boxes.length) {
        boxes = shapes.filter(function (s) {
            try { return token.test(s.getText().asString()); } catch (e) { return false; }
        }).sort(function (a, b) { return a.getTop() - b.getTop(); });
        boxes.forEach(function (s, i) { s.setTitle(prefix + (i + 1)); });
    }
    if (!boxes.length) {
        LOGO_INFO_ = 'Logos: no [k] boxes found on the slide.';
        return;
    }

    boxes.sort(function (a, b) {
        return parseInt(String(a.getTitle()).replace(prefix, ''), 10) - parseInt(String(b.getTitle()).replace(prefix, ''), 10);
    });

    // remove logos placed by an earlier run
    slide.getImages().forEach(function (img) {
        if (String(img.getTitle() || '').indexOf('SFPT_LOGOIMG_') === 0) img.remove();
    });

    var map = getLogoMap_(ss);
    var placed = 0, missing = [];

    boxes.forEach(function (box, i) {
        try { box.getText().setText(''); } catch (e) { }   // hide the placeholder text
        var row = rows[i];
        if (!row) return;
        var label = String(row[2] || row[1] || '');
        var link = map[normKey_(row[1]) + '|' + normKey_(row[2])];
        if (!link) { missing.push(label + ' (no link)'); return; }

        try {
            var img = fitLogoIntoBox_(slide, box, getLogoBlob_(link));
            img.setTitle('SFPT_LOGOIMG_' + (i + 1));
            placed++;
        } catch (e) {
            missing.push(label + ' (' + String(e.message).slice(0, 40) + ')');
        }
    });

    LOGO_INFO_ = 'Logos placed: ' + placed + (missing.length ? '. Missing: ' + missing.join(', ') : '.');
}

function updatePointTableSlide(ss) {
    if (!ss) ss = getSpreadsheet_();
    var sheet = ss.getSheetByName('POINT TABLE');
    if (!sheet) throw new Error('POINT TABLE tab not found.');

    var lastRow = sheet.getLastRow();
    var rows = [];
    if (lastRow >= 2) {
        rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues().filter(function (row) {
            return String(row[1] || '').trim() !== '';
        }).slice(0, 12);
    }

    var killPoint = getKillPoint_(ss);

    var presentation = SlidesApp.openById(SLIDES_ID);
    var slides = presentation.getSlides();
    if (!slides.length) throw new Error('No slide found in the presentation.');

    var slide = slides[0];
    var shapes = [];
    collectSlideShapes_(slide.getPageElements(), shapes);

    var columns = [
        {
            token: '{{TEAM}}',
            prefix: 'SFPT_TEAM_',
            fit: true, // long names get a smaller font, or the team tag if still too long
            get: function (row) { return row ? String(row[1] || '') : ''; },
            alt: function (row) { return row ? String(row[2] || '') : ''; }
        },
        {
            token: '{{TAG}}',
            prefix: 'SFPT_TAG_',
            get: function (row) { return row ? row[2] : ''; }
        },
        {
            token: '{{KILLS}}',
            prefix: 'SFPT_KILLS_',
            get: function (row) { return row ? row[5] : ''; }
        },
        {
            token: '{{POSITION}}',
            prefix: 'SFPT_POSITION_',
            get: function (row) {
                if (!row) return '';
                return (Number(row[6]) || 0) - (Number(row[5]) || 0) * killPoint;
            }
        },
        {
            token: '{{TOTAL}}',
            prefix: 'SFPT_TOTAL_',
            get: function (row) { return row ? row[6] : ''; }
        }
    ];

    columns.forEach(function (column) {
        var named = shapes.filter(function (shape) {
            return String(shape.getTitle() || '').indexOf(column.prefix) === 0;
        });

        if (named.length === 0) {
            named = shapes.filter(function (shape) {
                try {
                    return shape.getText().asString().trim() === column.token;
                } catch (e) {
                    return false;
                }
            }).sort(function (a, b) { return a.getTop() - b.getTop(); });

            if (named.length === 0) throw new Error('Could not find ' + column.token + ' placeholders in the first slide.');

            named.forEach(function (shape, index) {
                shape.setTitle(column.prefix + (index + 1));
            });
        }

        if (named.length !== 12) {
            throw new Error(column.token + ' needs exactly 12 boxes, but ' + named.length + ' were found.');
        }

        named.sort(function (a, b) {
            var aNum = parseInt(String(a.getTitle()).replace(column.prefix, ''), 10);
            var bNum = parseInt(String(b.getTitle()).replace(column.prefix, ''), 10);
            return aNum - bNum;
        });

        named.forEach(function (shape, index) {
            var rowData = rows[index] || null;
            var value = column.get(rowData);
            var text = (value === null || value === undefined) ? '' : String(value);
            if (column.fit) {
                fitTextIntoShape_(shape, text, String(shape.getTitle()), column.alt ? column.alt(rowData) : '');
            } else {
                shape.getText().setText(text);
            }
        });
    });

    // logos (slide only). A logo problem never stops the point table.
    try {
        placeLogos_(slide, shapes, rows, ss);
    } catch (e) {
        LOGO_INFO_ = 'Logos failed: ' + String(e.message).slice(0, 100);
    }
    Logger.log(LOGO_INFO_);

    presentation.saveAndClose();
    Logger.log('Google Slides point table updated.');
}

// ---------- PDF EXPORT (maximum quality: text and shapes stay vector) ----------

function getFinalPointTableFolder_() {
    var parent = DriveApp.getFolderById(FOLDER_ID);
    var folders = parent.getFoldersByName(FINAL_FOLDER_NAME);
    if (folders.hasNext()) return folders.next();
    return parent.createFolder(FINAL_FOLDER_NAME);
}

// No Slides API / Cloud project needed.
// NOTE: Google exports the WHOLE presentation. Keep the point table as the only slide.
function fileStamp_() {
    return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss');
}

function savePointTableAsPDF(stamp) {
    var blob = null;
    var lastError = '';
    try {
        var response = UrlFetchApp.fetch('https://docs.google.com/presentation/d/' + SLIDES_ID + '/export/pdf', {
            method: 'get',
            headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
            muteHttpExceptions: true
        });
        if (response.getResponseCode() === 200) {
            blob = response.getBlob();
            var header = blob.getBytes().slice(0, 5).map(function (b) {
                return String.fromCharCode(b < 0 ? b + 256 : b);
            }).join('');
            if (header !== '%PDF-') { lastError = 'Google Slides returned a non-PDF response.'; blob = null; }
        } else {
            lastError = 'HTTP ' + response.getResponseCode() + ': ' + response.getContentText().slice(0, 200);
        }
    } catch (e) { lastError = String(e.message || e); }

    if (!blob) {
        try {
            blob = DriveApp.getFileById(SLIDES_ID).getAs('application/pdf');
            var fallbackHeader = blob.getBytes().slice(0, 5).map(function (b) {
                return String.fromCharCode(b < 0 ? b + 256 : b);
            }).join('');
            if (fallbackHeader !== '%PDF-') throw new Error('Fallback did not return a valid PDF.');
        } catch (e2) {
            throw new Error('PDF export failed. ' + lastError + ' | ' + e2.message);
        }
    }
    blob.setContentType('application/pdf');
    blob.setName('SF ESPORTS ARENA - POINT TABLE - ' + (stamp || fileStamp_()) + '.pdf');
    var file = getFinalPointTableFolder_().createFile(blob);
    if (!file || file.getSize() <= 5) throw new Error('PDF file was not saved correctly.');
    Logger.log('Final high-quality PDF saved: ' + file.getUrl() + ' (' + file.getSize() + ' bytes)');
    return file;
}

// PNG of the point table (slide 1), saved next to the PDF with the same name.
// This is the largest picture Google gives for a slide. The PDF stays the sharpest version.
// Export slide 1 through the Slides REST API. LARGE is Google's maximum thumbnail size.
// Export the first slide directly from Google Slides without calling the Slides API.
function savePointTableAsPNG(stamp) {
    var presentation = SlidesApp.openById(SLIDES_ID);
    var slides = presentation.getSlides();
    if (!slides.length) throw new Error('PNG export failed: no slide found.');

    var pageId = slides[0].getObjectId();
    var exportUrl = 'https://docs.google.com/presentation/d/' +
        encodeURIComponent(SLIDES_ID) + '/export/png?id=' +
        encodeURIComponent(SLIDES_ID) + '&pageid=' + encodeURIComponent(pageId);

    var response = UrlFetchApp.fetch(exportUrl, {
        method: 'get',
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true,
        followRedirects: true
    });
    if (response.getResponseCode() !== 200) {
        throw new Error('Google Slides PNG export failed (' + response.getResponseCode() +
            '): ' + response.getContentText().slice(0, 220));
    }

    var blob = response.getBlob();
    var bytes = blob.getBytes();
    var signature = bytes.slice(0, 8).map(function (b) {
        var hex = (b < 0 ? b + 256 : b).toString(16);
        return hex.length === 1 ? '0' + hex : hex;
    }).join('');
    if (signature !== '89504e470d0a1a0a') {
        throw new Error('Google Slides export response is not a valid PNG image.');
    }

    blob.setContentType('image/png');
    blob.setName('SF ESPORTS ARENA - POINT TABLE - ' + (stamp || fileStamp_()) + '.png');
    var file = getFinalPointTableFolder_().createFile(blob);
    if (!file || file.getSize() <= 8) throw new Error('PNG file was not saved correctly.');

    Logger.log('Slide PNG saved in original slide resolution: ' + file.getUrl() +
        ' (' + file.getSize() + ' bytes; direct Slides export, no Slides API)');
    return file;
}

// ---------- DISCORD ANNOUNCEMENT ----------

// ---------- DISCORD ANNOUNCEMENT ----------
// Reads the webhook from Script Properties (key: DC_WEBHOOK).
// Posts the newly generated point-table PNG with a live top-three summary.
function postPointTableToDiscord_(pngFile, ss) {
    var props = PropertiesService.getScriptProperties();
    var webhook = String(props.getProperty('DC_WEBHOOK') || '').trim();
    if (!webhook) throw new Error('DC_WEBHOOK is missing from Script Properties.');

    var pointSheet = ss.getSheetByName('POINT TABLE');
    if (!pointSheet || pointSheet.getLastRow() < 2) {
        throw new Error('POINT TABLE has no ranked teams to announce.');
    }

    var rows = pointSheet.getRange(2, 1, Math.min(3, pointSheet.getLastRow() - 1), 7).getDisplayValues();
    var medals = ['🥇', '🥈', '🥉'];
    var leaderboard = [];
    for (var i = 0; i < rows.length; i++) {
        var teamName = String(rows[i][1] || '').trim();
        var totalPoints = String(rows[i][6] || '').trim();
        if (!teamName) continue;
        leaderboard.push(medals[i] + ' **' + teamName + '** — **' + (totalPoints || '0') + ' pts**');
    }
    if (!leaderboard.length) throw new Error('Could not read the top three teams from POINT TABLE.');

    var winner = String(rows[0][1] || 'the winning team').trim();
    var content = '🏆 **Congratulations, ' + winner + '!**\n' +
        'A great performance in the SF ESPORTS ARENA standings!\n\n' +
        '**TOP 3 LEADERBOARD**\n' + leaderboard.join('\n');

    var blob = pngFile.getBlob().setContentType('image/png');
    blob.setName(pngFile.getName());
    var payload = {
        payload_json: JSON.stringify({
            content: content,
            allowed_mentions: { parse: [] }
        }),
        'files[0]': blob
    };

    var response = null;
    var code = 0;
    var lastBody = '';
    // Respect Discord's Retry-After when available. Cloudflare 1015 responses
    // sometimes omit it, so use a cautious exponential cooldown (15/30/60 sec).
    for (var attempt = 0; attempt < 4; attempt++) {
        response = UrlFetchApp.fetch(webhook, {
            method: 'post',
            payload: payload,
            muteHttpExceptions: true
        });
        code = response.getResponseCode();
        if (code >= 200 && code < 300) break;
        lastBody = response.getContentText().slice(0, 240);
        if (code !== 429 || attempt === 3) {
            throw new Error('Discord webhook returned HTTP ' + code + ': ' + lastBody);
        }
        var waitSeconds = 0;
        try {
            var headers = response.getAllHeaders ? response.getAllHeaders() : {};
            var retryHeader = headers['Retry-After'] || headers['retry-after'];
            if (retryHeader) waitSeconds = Number(retryHeader);
        } catch (headerError) {}
        try {
            var parsed = JSON.parse(response.getContentText());
            if (parsed && parsed.retry_after != null) waitSeconds = Number(parsed.retry_after);
        } catch (jsonError) {}
        if (!(waitSeconds > 0)) waitSeconds = 15 * Math.pow(2, attempt);
        waitSeconds = Math.min(Math.max(waitSeconds, 2), 90);
        Logger.log('Discord rate limited (HTTP 429). Waiting ' + waitSeconds + ' seconds before retry ' + (attempt + 2) + '/4.');
        Utilities.sleep(Math.ceil(waitSeconds * 1000));
    }
    if (!response || code < 200 || code >= 300) {
        throw new Error('Discord webhook did not accept the PNG after retries. HTTP ' + code + ': ' + lastBody);
    }

    props.setProperty('SFA_DISCORD_LAST_POSTED_PNG_ID', pngFile.getId());
    Logger.log('Discord announcement sent for PNG: ' + pngFile.getUrl());
    return 'Discord announcement sent.';
}

// ---------- STATUS, TOAST, ONE-CLICK BUTTON ----------

// Writes progress into the status cell of the CONTROL row that was ticked.
function writeStatusCell_(msg) {
    try {
        var raw = PropertiesService.getScriptProperties().getProperty('SFA_STATUS_CELL');
        if (!raw) return;
        var info = JSON.parse(raw);
        if (new Date().getTime() - info.t > 60 * 60 * 1000) return; // older than 1 hour: ignore
        var sh = getSpreadsheet_().getSheetByName(info.sheet);
        if (!sh) return;
        sh.getRange(info.row, info.col).setValue(String(msg).slice(0, 200));
        SpreadsheetApp.flush();
    } catch (e) { }
}

function toast_(msg) {
    Logger.log('TOAST: ' + msg);
    writeStatusCell_(msg);
    try {
        var ss = getSpreadsheet_();
        if (ss) ss.toast(msg, 'SF ESPORTS ARENA', 5);
    } catch (e) { }
}

// Assign THIS function to your sheet button.
// Builds the ranking, updates the slide, saves BOTH exports, then posts the PNG.
function processFinalPointTable() {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
        toast_('Another run is in progress. Wait a minute and try again.');
        throw new Error('Another run is in progress.');
    }
    try {
        var ss = getSpreadsheet_();
        toast_('Calculating points...');
        var resultRows = calculatePointsFromInput(ss);
        if (!resultRows.length) throw new Error('MATCH INPUT has no match rows to process.');

        var bad = resultRows.filter(function (r) { return r[8] !== 'OK'; }).length;
        buildPointTable(resultRows, ss);
        SpreadsheetApp.flush();

        toast_('Updating slide...');
        updatePointTableSlide(ss);
        Utilities.sleep(3000);
        var stamp = fileStamp_();

        toast_('Exporting high-resolution PNG...');
        var pngFile = savePointTableAsPNG(stamp);

        // Try automatic Discord delivery immediately after the PNG is verified
        // and saved. A Discord failure must not prevent the PDF backup export.
        var discordStatus = '';
        var discordError = '';
        toast_('Posting PNG leaderboard to Discord...');
        try {
            discordStatus = postPointTableToDiscord_(pngFile, ss);
        } catch (sendError) {
            discordError = String(sendError.message || sendError);
            Logger.log('Automatic Discord delivery failed; use MANUAL DISCORD RECOVERY: ' + discordError);
        }

        toast_('Exporting high-quality PDF...');
        var pdfFile = savePointTableAsPDF(stamp);
        var summary = 'PNG + PDF saved in ' + FINAL_FOLDER_NAME + '. ' +
            (discordStatus || ('Discord delivery FAILED: ' + discordError)) +
            ' Rows needing a check: ' + bad +
            ' (red rows in MATCH RESULTS). ' + LOGO_INFO_;
        toast_(summary);
        Logger.log('Final PNG: ' + pngFile.getUrl());
        Logger.log('Final PDF: ' + pdfFile.getUrl());
        if (discordError) throw new Error('Point table and PNG/PDF saved, but automatic Discord delivery failed. Use MANUAL DISCORD RECOVERY. ' + discordError);
        return pdfFile;
    } catch (e) {
        toast_('FINAL BUILD FAILED: ' + String(e.message || e).slice(0, 170));
        throw e;
    } finally {
        lock.releaseLock();
    }
}

// END OF slides.gs

// Manual recovery: send the newest valid PNG already saved in the configured
// final Drive folder. This deliberately does NOT rebuild points or export files.
function sendLatestPointTableToDiscord() {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) throw new Error('Another point-table task is running. Try again shortly.');
    try {
        var folder = getFinalPointTableFolder_();
        var files = folder.getFiles();
        var latest = null;
        var prefix = 'SF ESPORTS ARENA - POINT TABLE - ';
        while (files.hasNext()) {
            var file = files.next();
            if (file.getMimeType() !== 'image/png' || file.getName().indexOf(prefix) !== 0) continue;
            if (!latest || file.getLastUpdated().getTime() > latest.getLastUpdated().getTime()) latest = file;
        }
        if (!latest) throw new Error('No point-table PNG found in the configured final Drive folder.');
        var props = PropertiesService.getScriptProperties();
        if (props.getProperty('SFA_DISCORD_LAST_POSTED_PNG_ID') === latest.getId()) {
            return 'Latest PNG was already sent successfully to Discord. No duplicate sent.';
        }
        // Verify the stored file is a real PNG before sending.
        var bytes = latest.getBlob().getBytes();
        var signature = bytes.slice(0, 8).map(function(b) {
            var n = b < 0 ? b + 256 : b;
            return ('0' + n.toString(16)).slice(-2);
        }).join('');
        if (signature !== '89504e470d0a1a0a') throw new Error('Latest Drive image is not a valid PNG.');
        var ss = getSpreadsheet_();
        toast_('Manual Discord recovery: sending latest saved PNG...');
        var result = postPointTableToDiscord_(latest, ss);
        var msg = result + ' File: ' + latest.getName();
        toast_(msg);
        Logger.log('Manual Discord recovery sent: ' + latest.getUrl());
        return msg;
    } finally {
        lock.releaseLock();
    }
}
