# AU Faculty PD Dashboard - final package

## What is in this package
- `dashboard/` - the administrator dashboard (open `index.html`). Only these emails pass the access screen:
  m.amin@ajman.ac.ae, hanin.a@ajman.ac.ae, s.gul@ajman.ac.ae, m.manakavalan@ajman.ac.ae, m.manakvalan@ajman.ac.ae
  (edit `ADMIN_EMAILS` near the end of `script.js` to change the list).
  The access screen is a courtesy screen, not security. Keep the dashboard in a folder that only these five people can open
  (SharePoint / Teams / admin-only Moodle area).
- `faculty-page/` - a SAMPLE faculty page built from the latest reports. Faculty type their own email address AND employee ID and see only
  their own Bronze missing requirements or completion message, with a Save/Print (PDF) button. It has no upload option.

## Each time the data changes
0. The Badge Report must include the **Employee ID** column (faculty without an ID are not included in the faculty page; the dashboard tells you how many).
1. Open `dashboard/index.html`, enter your email.
2. Upload the Badge Report, Course Report and (optional) Attendance Report.
3. College view -> **Create faculty self-service page**. A file `AU-Faculty-PD-Progress-<date>.html` downloads.
4. Replace the previously published faculty page with this file (same link stays valid). Done.

## Rules built in
- Bronze = 6 badges from 3 themes (at least 2 each) + 1 Discipline Specific Certificate, or EMC 1-5.
- Silver achievers are never shown Bronze missing requirements (Bronze columns show N/A).
- New faculty are not eligible for Bronze.
- The Heart of Teaching: the second badge (same title, or "Copy of") is counted as "The Heart of Teaching - Bonus Badge".
- Participation uses the course start date (Course Report, then the Badge Report's start-date column, then the issue date).
- Attendance report is optional and affects participation only, never tiers.

## College PD Achievement PDF
Dashboard -> College view -> Export PDF. Includes the clickable "Learn More About the AU PD Framework" button.

## Privacy notes
- Faculty page: records are encrypted with a key derived from the email address plus the employee ID, so the file lists no names
  and a wrong email or ID shows nothing. Someone who knows both a colleague's email and ID could still see that result.
- Browser lock: after a successful lookup the browser is locked to that person; it cannot be used to look up anyone else
  (clearing browser data or using another device resets this, so it only discourages casual browsing).
- A static page cannot verify identity. For real login (Microsoft Entra / AWS) use the separate secure package after IT approval.
- Contact shown on the faculty page: m.manakavalan@ajman.ac.ae (change `PORTAL_CONTACT` in `script.js`).
