# Quarterly 1:1 Meeting Scheduler (Google Apps Script)

This Google Apps Script automates scheduling of **quarterly 1:1 meetings** with team members. It ensures meetings are booked within preferred time slots, avoids holidays and weekends, creates a shared meeting minutes document, and sends automated follow-up emails with links.

## Features
- Automatically schedules quarterly 1:1 meetings for a list of users.
- Skips weekends, holidays, and custom blocked days.
- Restricts meetings to valid time slots (11am–1pm, 2pm–4pm).
- Creates a Google Doc for meeting minutes and links it to the calendar invite.
- Sends summary emails with meeting minutes link after each meeting.
- Uses Script Properties to keep track of scheduled meetings and docs.

## Setup Instructions
1. Go to [Google Apps Script](https://script.google.com/).
2. Create a new project and add the files from this repo:
   - `Code.js` (main script)
   - `appsscript.json` (project settings)
3. Update the `users` array in `Code.js` with your team members’ email addresses.
4. Run `scheduleQuarterlyOneOnOnesForUsers()` to schedule initial meetings.
5. Run `setupMinutesEmailTrigger()` once to set up automated email triggers.

## Notes
- No personal email IDs are included in this repo (placeholders only).
- Works with Google Calendar and Google Drive integration.
- Meeting notes are stored in Google Docs for easy collaboration.

## Example Workflow
- Script finds the next available slot in the quarter.  
- Books a 30-min 1:1 with you and your teammate.  
- Creates a meeting minutes doc linked in the event.  
- After meeting ends, sends a summary email to both participants.  

---

## ⚙️ Time-Saving Benefits
- Eliminates manual calendar coordination.
- Prevents scheduling conflicts by checking availability of both parties.
- Ensures structured quarterly cadence for performance check-ins.
- Reduces planning time from **hours to minutes** with automation.
- Provides ready-to-use templates and reusable automation.

---
