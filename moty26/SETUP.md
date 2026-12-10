# MOTY 26 preliminary round: connecting the Google Sheet

The page at `/moty26/` shows "Voting opens shortly" until it is connected to a sheet. To see it before then, open `/moty26/?preview` (rating works, nothing is sent).

This uses a **new** sheet and script. The MOTY 25 sheet and its script are left alone.

## 1. Make the sheet and paste the script (about 5 minutes)

1. Create a new Google Sheet, for example "MOTY26 preliminary round".
2. In the sheet, open **Extensions > Apps Script**.
3. Delete what is in `Code.gs`, paste in all of [`apps-script.gs`](apps-script.gs), and save.

## 2. Deploy it as a web app

1. Click **Deploy > New deployment**. Next to "Select type", click the cog and choose **Web app**.
2. Set **Execute as: Me** and **Who has access: Anyone**.
3. Click **Deploy** and allow the permissions Google asks for (it may warn that the app isn't verified: click **Advanced**, then **Go to … (unsafe)**; it's your own script).
4. Copy the **Web app URL** (it ends in `/exec`).

## 3. Put the URL in the page

In `moty26/index.html`, find this line near the top of the script and paste the URL between the quotes:

```js
const URL_="";
```

Commit that change (or send the URL to Claude to do it). Once GitHub Pages rebuilds, voting is open.

## While it runs

- **Votes** gets one row per voter with their 57 ratings. Sending again from the same browser replaces that voter's row.
- **Results** is rebuilt on every vote: points, average and how many of each rating per meme, ranked, with the top 32 highlighted. Ties are broken by more "Excellent meme", then more "Good meme", then fewer "Shit". If the 32nd and 33rd memes are level on points, both are flagged so you can decide.
- Voters must rate all 57 before they can send, so every meme is scored by everyone who voted.

## Closing the round

Reload the sheet, then use the **MOTY 26** menu > **Close voting**. The page then shows the round as closed and new ratings are refused. **Reopen voting** undoes it.

If you change the script later, use **Deploy > Manage deployments > Edit > Version: New version** so the URL stays the same.
