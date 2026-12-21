#!/bin/bash
#
# Publish the Moodle Assignment Uploader downloads to
# https://hub.accsoncall.com/uploader/
#
# The page is generated from whatever is present in the files/ directory, so
# adding the Windows build later is a matter of dropping the .exe in and
# re-running this script -- no HTML editing.
#
#   ./publish.sh
#
set -uo pipefail

WEB_ROOT="${WEB_ROOT:-/var/www/hub/uploader}"
FILES="$WEB_ROOT/files"
INDEX="$WEB_ROOT/index.html"

mkdir -p "$FILES"

# --- describe each download, if it is present -------------------------------
# name-on-disk | heading | platform note
CATALOGUE=(
"MoodleUploader-Windows.exe|Windows|Windows 10 or 11. Download, then double-click to run."
"MoodleUploader-Linux-x86_64|Linux|64-bit Linux. Run 'chmod +x' on the file, then launch it."
"MoodleUploader-source.zip|Source code|For running with Python directly. Requires Python 3.9 or later."
)

human() { numfmt --to=iec --suffix=B "$1" 2>/dev/null || echo "${1}B"; }

rows=""
missing_windows=1
for entry in "${CATALOGUE[@]}"; do
    file="${entry%%|*}"; rest="${entry#*|}"
    label="${rest%%|*}"; note="${rest#*|}"
    path="$FILES/$file"

    if [ -f "$path" ]; then
        [ "$file" = "MoodleUploader-Windows.exe" ] && missing_windows=0
        size=$(human "$(stat -c%s "$path")")
        built=$(date -r "$path" '+%d %b %Y')
        rows+="        <tr>
          <td><strong>$label</strong><br><span class=\"note\">$note</span></td>
          <td class=\"nowrap\">$size</td>
          <td class=\"nowrap\">$built</td>
          <td><a class=\"btn\" href=\"files/$file\">Download</a></td>
        </tr>
"
    fi
done

notice=""
if [ "$missing_windows" = "1" ]; then
    notice='      <div class="notice">
        <strong>Windows build not published yet.</strong>
        It is produced by the GitHub Actions workflow in the project repository.
        Run the &ldquo;Build Windows Executable&rdquo; workflow, download the
        <code>MoodleUploader-Windows</code> artifact, save it into
        <code>'"$FILES"'/</code> as <code>MoodleUploader-Windows.exe</code>,
        and run <code>publish.sh</code> again.
      </div>
'
fi

cat > "$INDEX" <<HTML
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow">
<title>Moodle Assignment Uploader - Accounts On Call</title>
<style>
  :root { color-scheme: light; }
  * { box-sizing: border-box; }
  body { margin:0; font:15px/1.6 -apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif;
         color:#1f2328; background:#f6f8fa; }
  header { background:#1a233f; color:#fff; padding:28px 20px; border-bottom:4px solid #0f8b8d; }
  header div { max-width:820px; margin:0 auto; }
  header h1 { margin:0 0 4px; font-size:22px; }
  header p { margin:0; opacity:.8; font-size:14px; }
  main { max-width:820px; margin:0 auto; padding:24px 20px 56px; }
  section { background:#fff; border:1px solid #d0d7de; border-radius:8px;
            padding:20px; margin-bottom:18px; }
  h2 { font-size:16px; margin:0 0 12px; }
  table { width:100%; border-collapse:collapse; }
  td { padding:12px 8px; border-top:1px solid #eaeef2; vertical-align:middle; }
  tr:first-child td { border-top:0; }
  .note { color:#57606a; font-size:13px; }
  .nowrap { white-space:nowrap; color:#57606a; font-size:13px; }
  .btn { display:inline-block; background:#0f8b8d; color:#fff; text-decoration:none;
         padding:7px 16px; border-radius:6px; font-size:14px; font-weight:600; }
  .btn:hover { background:#0c7173; }
  ol, ul { margin:0; padding-left:20px; }
  li { margin-bottom:7px; }
  code { background:#f6f8fa; border:1px solid #d0d7de; border-radius:4px;
         padding:1px 5px; font-size:13px; }
  .notice { background:#fdf7ec; border:1px solid #e9d8b8; border-left:3px solid #b54708;
            border-radius:6px; padding:12px 14px; font-size:14px; margin-bottom:16px; }
  .warn { background:#fdf2f0; border:1px solid #f0c8c2; border-left:3px solid #b42318;
          border-radius:6px; padding:12px 14px; font-size:14px; }
  footer { color:#57606a; font-size:12.5px; text-align:center; padding-bottom:30px; }
  @media (max-width:520px){ .nowrap{display:none} }
</style>
</head>
<body>
<header>
  <div>
    <h1>Moodle Assignment Uploader</h1>
    <p>Bulk-upload student assignments to Moodle &middot; Accounts On Call Institute</p>
  </div>
</header>

<main>
$notice
  <section>
    <h2>Download</h2>
    <table>
$rows    </table>
  </section>

  <section>
    <h2>How to use it</h2>
    <ol>
      <li>Install <strong>Google Chrome</strong> if it is not already on the machine. The
          uploader drives Chrome to do its work.</li>
      <li>Put all the assignment files for one Moodle assignment into a single folder.</li>
      <li>Name each file after the student&rsquo;s Moodle username, for example
          <code>sta0001.pdf</code>, <code>sta0001_Tutorial3.docx</code> or
          <code>Tutorial3_sta0001.pdf</code>.</li>
      <li>Start the uploader and enter the Moodle address, your username and password.</li>
      <li>Enter the <strong>Course ID</strong> and <strong>Assignment ID</strong>. Both appear in
          the assignment&rsquo;s web address in Moodle.</li>
      <li>Under <strong>Upload as</strong>, pick <strong>Student submissions</strong> or
          <strong>Feedback files</strong>. Feedback files are named after the student in the same
          way, and the assignment must have &ldquo;Feedback files&rdquo; enabled. Students are not
          notified unless you tick <strong>Notify students</strong>.</li>
      <li>To upload marks, pick <strong>Grades</strong> and choose an Excel (.xlsx) or CSV
          file with the headings <code>username</code> and <code>grade</code>. Existing grades
          are replaced; blank cells are skipped. No folder is needed.</li>
      <li>Choose the folder, check the <strong>File Types</strong> box, and select
          <strong>Start Upload</strong>.</li>
      <li>When it finishes, use <strong>Download Report</strong> to save a record of what
          succeeded and what did not.</li>
    </ol>
  </section>

  <section>
    <h2>Supported file types</h2>
    <p style="margin:0 0 10px">The uploader will send any of these:</p>
    <ul>
      <li><strong>Documents</strong> &mdash; .pdf, .doc, .docx, .odt, .rtf, .txt</li>
      <li><strong>Spreadsheets</strong> &mdash; .xls, .xlsx, .xlsm, .ods, .csv</li>
      <li><strong>Presentations</strong> &mdash; .ppt, .pptx, .ppsx, .odp</li>
    </ul>
    <div class="notice" style="margin:14px 0 0">
      <strong>Moodle applies its own limit as well.</strong> Each assignment has an
      &ldquo;Accepted file types&rdquo; setting, and most assignments on this site are
      currently set to accept <code>.pdf</code> only. If Moodle refuses a file, a teacher
      or administrator needs to widen that setting on the assignment itself &mdash; the
      uploader cannot override it.
    </div>
  </section>

  <section>
    <h2>Before you start</h2>
    <div class="warn">
      The uploader signs in to Moodle <strong>as you</strong> and submits work on behalf of
      students. Use your own account, never a shared one, so that the audit trail in Moodle
      is accurate. Your password is only held in memory for the duration of the run &mdash;
      it is never written to disk.
    </div>
  </section>

  <section>
    <h2>If something goes wrong</h2>
    <ul>
      <li><strong>&ldquo;No student with username &hellip;&rdquo;</strong> &mdash; the filename does
          not match a username on that assignment&rsquo;s grading page. Check the spelling and
          that the student is enrolled.</li>
      <li><strong>A file was skipped</strong> &mdash; the log lists the reason. Usually the
          extension is not in the File Types box, or it is a temporary file such as
          <code>~\$report.docx</code>.</li>
      <li><strong>Moodle rejects the file</strong> &mdash; the assignment&rsquo;s accepted types
          or size limit. The log shows what Moodle reported.</li>
      <li>Save the report and send it to IT support if you need help.</li>
    </ul>
  </section>
</main>

<footer>
  Accounts On Call Institute &middot; internal tool &middot; published $(date '+%d %B %Y')
</footer>
</body>
</html>
HTML

chmod 644 "$INDEX"
find "$FILES" -type f -exec chmod 644 {} \;
chmod 755 "$WEB_ROOT" "$FILES"

echo "Published to $INDEX"
echo "Downloads offered:"
for entry in "${CATALOGUE[@]}"; do
    file="${entry%%|*}"
    [ -f "$FILES/$file" ] && echo "  - $file ($(human "$(stat -c%s "$FILES/$file")"))"
done
[ "$missing_windows" = "1" ] && echo "  (Windows build not present -- see the notice on the page)"
exit 0
