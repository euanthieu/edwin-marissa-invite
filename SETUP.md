# Edwin & Marissa: invitation setup

## 1. Fill in the details
Open `index.html` and edit the `CONFIG` block near the bottom. Set `start` to the real date and time (the date in it now is only a sample). Also update the times, program, dress code, gifts line and RSVP deadline.

## 2. Connect the Google Sheet (about 5 minutes)
1. Open the **Wedding Dela Pena** sheet, then go to **Extensions → Apps Script**.
2. Delete the starter code, paste in all of `apps-script.gs`, and save.
3. Set `SITE_URL` to wherever the invitation will live (see step 3; you can come back to this).
4. Click **Deploy → New deployment → Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Authorize when asked. Google shows an "unverified app" warning because it's your own script: Advanced → Go to project.
5. Copy the **Web app URL** (ends in `/exec`) and paste it into `scriptUrl` in `index.html`.
6. Reload the sheet. A new **Invitation** menu appears. Run **Invitation → Make / refresh invite links**. Columns E–H fill in: Code, Invite link, Seats, Replied at.
7. Set **Seats** above 1 for anyone allowed to bring others (e.g. a whole family on one link).

After you change the script code, use **Deploy → Manage deployments → Edit → New version**. The URL stays the same.

## 3. Put it on Vercel
It's a plain static site (`index.html` + `photos/`), so there's no build step.

**Option A: CLI**
```
npm i -g vercel
cd invite
vercel          # first deploy: answer the prompts, Framework = Other
vercel --prod   # publish to your production URL
```
**Option B: GitHub**
Push the `invite` folder to a repo, then in Vercel choose **Add New → Project → Import** that repo. Set Framework Preset to **Other** and leave the build command and output directory empty.

Once it's live, copy the URL (e.g. `https://edwin-marissa.vercel.app/`) into `SITE_URL` in the Apps Script. Run **Invitation → Make / refresh invite links** again so column F uses the real address. You can add a custom domain under Project → Settings → Domains.

## 4. Send the links
Send each person their **Invite link** from column F (e.g. `…/#lola-lina`). It greets them by name and fills in their name. A link without `#code` still works as a general invite. Those replies show "On guest list: No" in the log.

## Where replies show up
- **Guests tab, column D (RSVP)**: `Yes (2)` or `No`. Filter or count this column for headcount.
- **RSVP Responses tab**: every submission with its time, mobile number and message (good material for the program).

## Notes
- Renaming a guest later doesn't change their code, so links you've already sent keep working.
- Names typed in lowercase are shown capitalised ("lola lina" → "Lola Lina").
- Optional music: add an mp3 to the folder and set `music: "our-song.mp3"`. A play button appears in the corner.
