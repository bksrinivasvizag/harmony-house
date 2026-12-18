# Harmony House: one page for all the Harmony House apps

This app is one page with links to the Harmony House apps: HH Ledger, HH Electricity, Enquiries & Quotations,
HH Notes & Works, Phones & Internet, Banks Ledger, and any others you add. It works like Local Control:

- Each person signs in with a **4-digit PIN** and sees only the apps an admin ticked for them.
- **Admins** see every app, and an **Admin** button with these pages:
  - **Access:** people across the top, apps down the side, grouped. A tick works at once on every device.
  - **Apps:** the list of apps, with **Open**, **Edit** and **Remove**. **Edit** opens a page of its own for that app.
  - **Add app:** name, address, group, icon and a short note. **Show this app** hides an app from everyone for a
    while, and keeps who may open it.
  - **People:** type a 4-digit PIN, or leave it empty for a random one. The PIN is shown once, in the blue bar, and
    only a check value is kept, never the PIN. **New PIN** gives a random one. **Sign out** signs that person out on
    every device and keeps their PIN. Untick **May sign in** to switch someone off. Two people can't have the same
    PIN, and at least one admin must always be able to sign in.
  - **Activity log:** who signed in, what they opened, and every wrong PIN (never the PIN itself).
  - **This device:** the name of this device in the log, **Open the Excel file**, **Sync now**, and **Disconnect
    this device**.
- Opening an app opens it in a new tab or window. Each app keeps its own Microsoft sign-in, as it does now.

Everything is kept in one Excel file in OneDrive: `Harmony House/Harmony House.xlsx`. Only admins see the link to
it. It has four tabs:

| Tab | What it holds |
|---|---|
| **Apps** | Name, Group, Address, Icon, Show (Yes / No), Notes, Order (1, 2, 3… the order of the tiles; set it with the arrows under Admin → Apps) |
| **People** | Name, Team, Admin (Yes / No), May sign in (Yes / No), Last seen. *PIN check* and *Signed out at* are hidden columns. |
| **Access** | One row per tick: Person and App. The IDs are in hidden columns. |
| **Log** | The newest 2000 events, newest first |

Admins can also change these tabs in Excel. Rows typed in Excel work too, for example a new app, or a row on
**Access** with a person's name and an app's name. A blank **Show** or **May sign in** counts as Yes. A person added
in Excel gets their PIN in the app (**People → New PIN**). Other tabs added to the file are not kept when the app
saves.

The app works without internet with the copy it keeps on the device. It saves changes and log entries to OneDrive
when it is back online. A daily backup copy goes to `Harmony House/Backups`.

## What the PIN does and does not protect

The PIN decides which apps each person **sees** on this page, like Local Control. The apps themselves still sign in
with the one Harmony House Microsoft account, as they do now. So someone who knows an app's address, on a device
where that app is already signed in to Microsoft, can open it without this page. To keep it that way:

- let only admins sign devices in to Microsoft (the person signing in sees the Microsoft password prompt, not the
  PIN), and don't tell volunteers the Microsoft password;
- when someone leaves, use **Remove** or untick **May sign in**; their PIN stops working at the next sync.

After 5 wrong PINs a device waits 5 minutes, then twice as long each time. A person stays signed in on a device for
30 days, or until they press **Sign out**.

---

## Setup (once)

### Step 1. Put the app online (GitHub Pages)

> **Done (18 Dec 2026):** the repository https://github.com/bksrinivasvizag/harmony-house exists with the app
> uploaded and Pages turned on. The app is at https://bksrinivasvizag.github.io/harmony-house/ .
> Go straight to Step 2; the rest of Step 1 is kept for reference.

1. Sign in at https://github.com (account `bksrinivasvizag`) and click **New repository**.
2. Name it `harmony-house`, choose **Public** (free Pages needs public), and click **Create repository**.
   Only the app's code becomes public. It has no PINs, names or passwords; the Excel file stays private in OneDrive.
3. Upload `index.html`, `app.js`, `config.js`, `xlsx.js`, `sw.js`, `manifest.webmanifest` and the `icons` folder.
   The `tests` folder is not needed.
4. **Settings → Pages**: **Deploy from a branch**, branch **main**, folder **/ (root)**, **Save**.
5. After a minute or two the app is at `https://bksrinivasvizag.github.io/harmony-house/`.

### Step 2. Let it sign in with Microsoft

> **Done (18 Dec 2026):** the app address was added to the HH Ledger registration as a
> Single-page application redirect URI. Go straight to Step 3.

`config.js` already uses the HH Ledger's app registration (as HH Notes & Works does). Add this app's address to it:

1. Go to https://entra.microsoft.com → **App registrations** → open the **HH Ledger** registration.
2. **Authentication** → under **Single-page application**, **Add URI**:
   `https://bksrinivasvizag.github.io/harmony-house/` (exactly, with the final `/`).
3. **Save**.

### Step 3. Connect the first device and create the first admin

1. Open the address from Step 1 and click **Sign in with Microsoft**. Use the Harmony House Microsoft account (the
   one whose OneDrive has HH Ledger). Choose **Accept** the first time.
2. The app makes `Harmony House/Harmony House.xlsx` in OneDrive and asks for the **first admin**: your name and a
   4-digit PIN. Leave **Add the Harmony House apps to start with** ticked to get the six apps.
3. Under **Admin → People**, add the others. Under **Admin → Access**, tick who may open what.

### Step 4. Install on each device

On each device, an admin opens the address, installs it, and clicks **Sign in with Microsoft** once. After that,
everyone uses their own PIN there.

| Device | How to install |
|---|---|
| **Windows** (Chrome or Edge) | Click the **Install** icon at the right of the address bar, or Edge: **… → Apps → Install this site as an app**. |
| **Android** (Chrome) | Menu **⋮ → Add to Home screen → Install**. |
| **iPad / iPhone** (Safari) | **Share** button → **Add to Home Screen**. Then open the app **from the new icon** and sign in there. |

Give each device a name under **Admin → This device**, for example "Office computer", so the activity log says
where something happened.

---

## Testing on this computer

```
python tests/mock_onedrive.py . <empty test folder>
```

This serves the app at `http://localhost:8785/` and `http://127.0.0.1:8786/` (two pretend devices) with a pretend
Microsoft sign-in and OneDrive kept in the test folder. Never give it the real OneDrive folder: it writes there.
