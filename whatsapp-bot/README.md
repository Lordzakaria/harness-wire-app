# WhatsApp assistant

Send the wire-list exports to a WhatsApp number and get the comparison back.

**How it works for the user**
1. Send the **stock matrix** export (.xls / .xlsx / .htm). Write `stock` as the caption if it holds only one or two refs.
2. Send the **wire list of the ref(s) to launch**. As soon as both are there, the assistant compares them, replies with the closest stock refs and sends the **full Excel report** (summary, results, ranking, heatmaps, all splice groups and wire differences).
3. Then just ask, in French, Darija/Arabic or English, for example:
   - "Quel est le meilleur stock pour 067R ?"
   - "Envoie-moi l'écart de coupe pour 067R, 4544S et 9027S depuis le stock"
   - "Détail de 067R contre 2633S en Excel"
   - "Mets la tolérance de longueur à 2 mm"

Without an AI key (`ANTHROPIC_API_KEY` empty), it still works with short commands: `refs`, `run`, `gap`, `gap 240132633S`, `pair 067R 2633S`, `excel`, `excel gap`, `excel 067R 2633S`, `tol 2`, `reset`.

Only the numbers in `ALLOWED_NUMBERS` can use it. Each number has its own wire lists and results.

---

## Setup (about 45 minutes, once)

You need: the GitHub repository from the main README, a Facebook account, and a phone number for the assistant.

### A. Meta: WhatsApp Business account
1. Go to **developers.facebook.com** > **My Apps** > **Create app** > use case **Other** > type **Business** > give it a name (for example `Harness Wire Assistant`).
2. In the app, add the product **WhatsApp** > **Set up**. Meta creates a WhatsApp Business account with a **free test number**.
3. **WhatsApp > API Setup**:
   - note the **Phone number ID**;
   - under **To**, add your own WhatsApp number and confirm it with the code you receive (the test number can talk to up to 5 numbers you add here).
   - Later, to use your own number instead of the test number: **Add phone number** (it must not be used on WhatsApp already; Meta asks for business verification).
4. **Permanent token** (the token shown on API Setup expires after 24 hours):
   **business.facebook.com > Settings > Users > System users > Add** (role Admin) > **Assign assets**: your app (full control) and your WhatsApp account (full control) > **Generate new token**, choose your app, expiry **Never**, permissions `whatsapp_business_messaging` and `whatsapp_business_management`. Copy the token.
5. **App settings > Basic**: copy the **App secret**.

### B. Render: the server
1. Create a free account on **render.com** with your GitHub account.
2. **New > Blueprint** > choose the `harness-wire-app` repository. Render reads `render.yaml` and asks for the values:
   - `WHATSAPP_TOKEN`: the permanent token (A.4)
   - `PHONE_NUMBER_ID`: from A.3
   - `APP_SECRET`: from A.5
   - `ALLOWED_NUMBERS`: your number with country code, no `+`, for example `212612345678`. Several numbers: separate with commas.
   - `ANTHROPIC_API_KEY`: optional, from **console.anthropic.com** (paid by use) for natural-language answers. Leave empty to use short commands.
3. **Apply**. When it shows **Live**, open the service: its address looks like `https://harness-wire-whatsapp.onrender.com`. Opening it in a browser should say "assistant is running".
4. In the service **Environment** tab, copy the generated `VERIFY_TOKEN`.

### C. Connect WhatsApp to the server
1. Back in Meta: **WhatsApp > Configuration > Webhook > Edit**:
   - Callback URL: `https://harness-wire-whatsapp.onrender.com/webhook` (your Render address + `/webhook`)
   - Verify token: the `VERIFY_TOKEN` from B.4
   - **Verify and save**.
2. **Webhook fields > messages > Subscribe**.
3. From your phone, send `hello` to the test number: the assistant answers. Then send the stock matrix and a ref file.

---

## Good to know
- **Free Render plan**: the server sleeps after 15 minutes without messages. The first message after a pause takes about a minute to be answered, and wire lists sent earlier may have to be sent again after a restart (the free plan has no permanent disk). The **Starter** plan (about 7 USD/month) stays awake; add a disk mounted at `/var/data` and set `DATA_DIR=/var/data` to keep the wire lists.
- **Confidentiality**: files pass through WhatsApp (Meta) and your Render server. Ask SEWS IT before sending real wire lists. Only the numbers in `ALLOWED_NUMBERS` get an answer, and messages that are not signed by Meta are refused.
- **Local test without WhatsApp**: `npm install` then `npm test -- matrix.xls single.xls` runs the whole flow against a fake WhatsApp API and writes the Excel files to `test/out/`.
