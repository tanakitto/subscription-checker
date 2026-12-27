# Subscription Checker

A free Google Sheet that reads the receipts in your Gmail and lists the subscriptions you are paying for, so you can cancel the ones you forgot about.

It runs inside your own Google account. There is no server, no sign-up and no tracking.

**[Make your own copy (English)](https://docs.google.com/spreadsheets/d/1bZDktuqLd3VMa31y4gJDqv1jid4xfLRVpkBtdBAvUa8/copy)** · **[ทำสำเนาฉบับภาษาไทย](https://docs.google.com/spreadsheets/d/1zGtG9VbRHAKtssitr8yG3he6BaIgdbS1HIAzy5AFJsQ/copy)** · [Guide in English](https://tanakitto.me/subscription-checker/en/) · [คู่มือภาษาไทย](https://tanakitto.me/subscription-checker/)

## How to use it

1. Open the link above and click **Make a copy**. The sheet is now yours.
2. In the menu bar, click **▶ Subscription Checker > Find my subscriptions**.
3. Google asks for permission. You will see "Google hasn't verified this app": click **Advanced**, then **Go to Subscription Checker**, then **Allow**. (Why the warning? See below.)
4. Wait one to two minutes. Your list appears, with the cost per year, the next charge date and a "How to cancel" link for each service.
5. Choose **Yes** or **No** under "Still using it?". The sheet adds up what you can save.

## What it can and cannot do

The script asks for two permissions. They are the whole list in [`appsscript.json`](apps-script/appsscript.json).

| Permission | What it means |
|---|---|
| `gmail.readonly` | Read your email. It cannot send, change or delete anything. |
| `spreadsheets.currentonly` | Edit the one sheet it lives in. It cannot open your other files. |

It has **no** permission to contact a website or server (`script.external_request` is not requested), so it has no way to send your data anywhere. Google enforces this, not the code. The author never sees your sheet or your email.

Other choices made for safety:

- It never cancels anything for you, and never clicks a link.
- "How to cancel" links come from a fixed list in the code, never from an email, so a phishing email cannot plant a link.
- Text taken from emails cannot run as a spreadsheet formula.
- A test fails the build if a third permission is added or if the code contains a call that could send data out.

## Check it yourself

- Read the code here, or in your own copy under **Extensions > Apps Script**. It is two short files. You can paste them into any AI assistant and ask whether they are safe.
- The copy page has a **View Apps Script file** button, so you can read the code before you copy anything.
- Remove the script's access at any time: <https://myaccount.google.com/connections>.

## Why Google shows a warning

Your copy is a private script that only you run, and Google shows "hasn't verified this app" for every such script that reads Gmail. Removing the warning needs a paid yearly security assessment, which does not make sense for a free tool. The permission screen that follows the warning is Google's own, and it lists exactly the two permissions above.

## Limits

- It only finds services that email a receipt to this Gmail account. Add the others by hand under the list.
- Costs and dates are estimates read from emails. Check the receipt before you decide.
- It reads up to 300 recent billing emails and opens up to 54 of them in full per scan, to stay inside Gmail's limits. A price rise can be missed if the older receipt was not opened.
- Tested with English and Thai receipts. Other languages may be missed.
- Some payment companies do not name the service in their receipts. Those rows say so.

## Languages

The sheet comes in English and Thai. Both use the same code: every word shown on screen lives in one table (`TEXT` in `Detect.gs`), and the sheet shows Thai when it has a tab named `เริ่มต้น`.

## Files

- `apps-script/Code.gs`: the menu, the Gmail reading and the sheet writing.
- `apps-script/Detect.gs`: the rules that turn an email into a subscription. No Google calls.
- `apps-script/appsscript.json`: the permissions.
- `dist/Code.gs`: the two files joined, as pasted into the sheet.
- `test/test.js`: 34 tests that run the real files against a fake Gmail. All mailbox data in the tests is invented.

Run the tests with Node 18 or later:

```bash
node test/test.js
```

## Privacy

See [PRIVACY.md](PRIVACY.md). Short version: nothing is collected.

## License

MIT
