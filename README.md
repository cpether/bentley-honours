# Bentley CC honours tables

Turns the "Bentley CC Honours Boards" Google Sheet into images and HTML for the club's
Pitchero and Play-Cricket sites. The images live at fixed web addresses, so after the sheet
changes, both sites show the new version without anyone editing them.

## How to update

1. Edit the Google Sheet. Keep it published: File > Publish to the web > Entire document,
   with "Automatically republish when changes are made" ticked.

2. Either wait: a check runs every morning at 06:00 (UK time in winter, 07:00 in summer) and publishes if
   anything changed. Or publish now: open
   [Publish honours tables](https://github.com/cpether/bentley-honours/actions/workflows/publish.yml),
   click **Run workflow**, then **Run workflow** again. Wait about 5 minutes after editing
   the sheet first, because Google takes a few minutes to republish it.

3. The images update at the addresses below within about 10 minutes. If a run fails,
   GitHub emails you; the run's log says which table and why.

## Showing an image on a page

- **Pitchero** (BBCode): `[img]https://cpether.github.io/bentley-honours/club-officials.png[/img]`
- **Play-Cricket** (editor's Source view):
  `<img src="https://cpether.github.io/bentley-honours/club-officials.png" alt="Bentley CC Club Officials" style="max-width:100%">`

Swap in the image name from the table below. The code for every Play-Cricket document is in
[play-cricket.md](play-cricket.md).

The full code for each Pitchero honours page (trophy pages, Club Records, Hundred Club,
Five Wicket Hauls) is in
[pitchero.md](pitchero.md). The trophy photos are in `trophies/` and are published at
`https://cpether.github.io/bentley-honours/trophies/<name>.jpg`. To change one, replace the
file in `trophies/` with the same name and run the workflow.

## Tables

| Table | Image | HTML |
|---|---|---|
| Club Officials | https://cpether.github.io/bentley-honours/club-officials.png | [html/Club Officials.html](html/Club%20Officials.html) |
| Captains | https://cpether.github.io/bentley-honours/captains.png | [html/Captains.html](html/Captains.html) |
| 1st XI Trophy Winners | https://cpether.github.io/bentley-honours/1st-xi-trophy-winners.png | [html/1st XI Trophy Winners.html](html/1st%20XI%20Trophy%20Winners.html) |
| 2nd XI Trophy Winners | https://cpether.github.io/bentley-honours/2nd-xi-trophy-winners.png | [html/2nd XI Trophy Winners.html](html/2nd%20XI%20Trophy%20Winners.html) |
| 3rd XI Trophy Winners | https://cpether.github.io/bentley-honours/3rd-xi-trophy-winners.png | [html/3rd XI Trophy Winners.html](html/3rd%20XI%20Trophy%20Winners.html) |
| 4th XI Trophy Winners | https://cpether.github.io/bentley-honours/4th-xi-trophy-winners.png | [html/4th XI Trophy Winners.html](html/4th%20XI%20Trophy%20Winners.html) |
| Club Awards | https://cpether.github.io/bentley-honours/club-awards.png | [html/Club Awards.html](html/Club%20Awards.html) |
| Other Awards | https://cpether.github.io/bentley-honours/other-awards.png | [html/Other Awards.html](html/Other%20Awards.html) |
| Duck Page | https://cpether.github.io/bentley-honours/duck-page.png | [html/Duck Page.html](html/Duck%20Page.html) |
| Sixes League | https://cpether.github.io/bentley-honours/sixes-league.png | [html/Sixes League.html](html/Sixes%20League.html) |
| Colt Awards | https://cpether.github.io/bentley-honours/colt-awards.png | [html/Colt Awards.html](html/Colt%20Awards.html) |
| Hundred Club | https://cpether.github.io/bentley-honours/hundred-club.png | [html/Hundred Club.html](html/Hundred%20Club.html) |
| Five Wicket Hauls | https://cpether.github.io/bentley-honours/five-wicket-hauls.png | [html/Five Wicket Hauls.html](html/Five%20Wicket%20Hauls.html) |
| 1st XI Records | https://cpether.github.io/bentley-honours/1st-xi-records.png | [html/1st XI Records.html](html/1st%20XI%20Records.html) |
| 2nd XI Records | https://cpether.github.io/bentley-honours/2nd-xi-records.png | [html/2nd XI Records.html](html/2nd%20XI%20Records.html) |
| 3rd XI Records | https://cpether.github.io/bentley-honours/3rd-xi-records.png | [html/3rd XI Records.html](html/3rd%20XI%20Records.html) |
| 4th XI Records | https://cpether.github.io/bentley-honours/4th-xi-records.png | [html/4th XI Records.html](html/4th%20XI%20Records.html) |
| T20 Records | https://cpether.github.io/bentley-honours/t20-records.png | [html/T20 Records.html](html/T20%20Records.html) |

The HTML files are the same tables as HTML, styled like the Play-Cricket originals. To use
one instead of an image, open it, click "Copy raw file", and paste it into the Play-Cricket
editor's Source view in place of the old table.

## How it works

`build.py` downloads the published sheet as an .xlsx file, builds each table from the copy of
the Play-Cricket table in `templates/` (headings kept, data rows restyled light and dark), checks
the result matches the sheet, and renders it to a PNG with headless Chrome. The workflow
commits any changed HTML and publishes the images to GitHub Pages.

- Run it on a Mac: `uv run build.py` (needs [uv](https://docs.astral.sh/uv/) and Google Chrome).
  Output goes to `html/` and `site/`.
- The run stops with an error if a sheet tab's headings no longer match its template, or a
  row has text in an extra column, because the template sets the columns. To change a table's
  columns or headings, change the template in `templates/<Play-Cricket doc id>.html`. T20 Records
  has no Play-Cricket page, so its template is `templates/t20-records.html`.
- `uv run build.py --refresh-templates` re-copies the tables from bentley.play-cricket.com,
  skipping any page that no longer has a table (for example, one that now shows an image).
- The Records tabs keep Play-Cricket's exact layout: change any text freely, but keep the merged
  cells as they are. The run stops and names the cells if the merges no longer match. Rows
  below the template, such as the notes under the 2nd to 4th XI tables, stay off the images.
