# Email the customer (form button)

Next to every **WhatsApp customer** button on the foreman form there is now an **Email customer** button (stage updates, on hold, work resumed). It appears when the car has an **Owner email**.

- **Capturing the address:** optional "Owner email" in the add-vehicle dialog (reception and workshop) and on every car card. It travels with the car through reception → workshop, the daily sync and "restore from server", and is stored in **Vehicle History column O ("Owner Email")**. Older sheets get the column heading automatically on the next sync.
- **What is sent:** the form sends only the registration, owner name, job, message type (stage / hold / resume), stage id and address. The write script builds the text itself from the Stages sheet "Customer Message" (hold/resume wording is fixed in the script), so the form cannot send free text. The email is sent under the workshop name; set Config `Reply-To Email` to receive replies.
- **Limits:** needs the form token; 3 emails per car per day; stops at Google's daily quota; the same message is not re-sent unless the foreman confirms "send again". Config `Customer Emails` = `off` disables it.
- **Record:** every attempt is a row in the **Email Log** tab (time, reg, to, kind, stage, subject, sent by, status).
- **Staging:** `sendMail_` redirects to Config `Test Email` (or sends nothing) when `Environment` = `staging`; `stagingAnonymise` replaces stored customer emails.
- **Backlog:** the template has an optional **Owner Email** column (M); the importer validates it and writes it to Vehicle History column O.
