# Installing TidyCheck in Word

TidyCheck adds a **Check Document** button to Word's **Home** tab. It opens a panel on the right that
lists problems in your document (headings, figure and table captions, styles) and jumps to each one when you
click it.

**You need:** Word for Microsoft 365, Word 2021 or Word 2019 on Windows, and an internet connection
when Word starts. Installing takes about a minute, needs no administrator rights and only has to be done once.

Your document never leaves your computer: the panel runs inside Word and only downloads the add-in itself
from its website.

---

## Install (one minute)

1. On the Windows computer where you use Word, open the TidyCheck page you were given
   (it looks like `https://<name>.github.io/tidycheck/`) and click **Copy install command**.
2. Press **Windows key + R**, then **Ctrl + V**, then **Enter**.
   A black window opens and says *Done. Close Word and open it again.* You can close it.
3. Close Word completely (all Word windows) and open it again.

The **Check Document** button is now at the right end of the **Home** tab (group *TidyCheck*).
It stays there the next time you start Word.

> *Screenshot: the TidyCheck page with a blue "Copy install command" button and three numbered steps.*

**What the command does:** it downloads the add-in's description file (`manifest.xml`) to
`%APPDATA%\TidyCheck.xml` and adds one value, `TidyCheck`, under
`HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\WEF\Developer`, which tells Word to load the add-in described
in that file. It only uses `curl` and `reg`, which come with Windows, and changes nothing outside your own
Windows account. The full command is shown on the TidyCheck page under *What does the command do?*

---

## Other ways to install

### For IT administrators: install it for everyone

An administrator of your organisation's Microsoft 365 can install the add-in for you (or for a group)
with nothing for the users to do:

1. Go to the **Microsoft 365 admin center** → **Settings** → **Integrated apps** → **Upload custom apps**.
2. Choose **Office Add-in**, then give the link to the manifest
   (`https://<name>.github.io/tidycheck/manifest.xml`) or upload the downloaded file.
3. Assign the users, accept the permissions (*read and write document*) and **Deploy**.

It can take a few hours (up to 24) until the button appears in Word for the assigned users.

### If your organisation blocks the command: shared folder

Use this only if the command above doesn't work on your laptop.

1. Download the manifest: open `https://<name>.github.io/tidycheck/manifest.xml`, press **Ctrl + S** and save
   it as **tidycheck-manifest.xml** in a new folder, for example **Documents\TidyCheck**.
2. Right-click the folder → **Properties** → **Sharing** tab → **Share…** → **Share** → **Done**.
   Copy the **Network Path** shown in the *Sharing* tab (it looks like `\\YOUR-LAPTOP\TidyCheck`).
   If **Share…** is greyed out or asks for an administrator password, ask your IT department to use the
   admin method above.
3. In Word: **File** → **Options** → **Trust Center** → **Trust Center Settings…** → **Trusted Add-in Catalogs**.
   Paste the network path into **Catalog Url**, click **Add catalog**, tick **Show in Menu**, click **OK** twice
   and restart Word.
4. In Word: **Home** → **Add-ins** → **More Add-ins** (or **Insert** → **Get Add-ins**) → **SHARED FOLDER** →
   **TidyCheck** → **Add**.

---

## Using it

1. Open your document and click **Home** → **Check Document**. The panel opens on the right and checks
   the document straight away (a 150-page document takes about a second).
2. The problems are grouped by type, with counts for **errors**, **warnings** and **info** at the top
   (click a count to hide or show that kind; a hidden kind gets a dashed outline).
3. **Click a problem** and Word selects that place in the document. If you have edited the document
   in the meantime, the panel tells you so; click **Run again** to refresh the list.
4. To hide a problem you don't want to fix, click the crossed-out eye next to it (**Undo** brings it back).
   Hidden problems stay hidden for this document; click the **… ignored** button next to the counts to see
   them again.
5. The **Settings** tab lets you switch checks on and off, change how strict they are, choose your caption
   style and labels (for example *Figure* / *Table* or *Abbildung* / *Tabelle*) and the list of allowed styles.
   The list of problems follows your changes at once. Settings are stored **inside the document** – save the
   document to keep them. Use **Export** / **Import** to copy your settings to another document.
6. The panel is in English or Italian, following Word's language. To change it, use **Settings** →
   **Language** (this choice is kept on your computer, not in the document).
7. **Keyboard:** in the list, the arrow keys move between problems (← → reach the eye button), **Enter**
   selects the problem in the document, and **Tab** moves on to the next group. Screen readers announce the
   result of each check.

> *Screenshot: Word with the document on the left and the TidyCheck panel on the right. The panel shows
> "Run again", the counts "3 errors · 5 warnings · 1 info", and a list such as "Skipped heading level –
> Heading 3 comes right after Heading 1". The clicked heading is highlighted in the document.*

---

## Updates

- **Updates are automatic.** The add-in is loaded from its website each time Word starts, so you get
  new versions without doing anything. Close and reopen Word to get an update immediately.
- **Rarely you will be asked to install again** (for example when the button or name changes): run the
  install command from the TidyCheck page again and restart Word. (Shared folder: download the manifest again
  into your *TidyCheck* folder, keeping the same file name.)
- **If Word keeps showing an old version:** close Word, open File Explorer, paste
  `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\` into the address bar, delete everything in that folder,
  and start Word again. (This only clears Word's add-in cache; your documents are not affected.)

## Troubleshooting

| Problem | What to do |
| --- | --- |
| The black window shows a `curl:` error | No internet connection, or your network blocks the site. Check that the TidyCheck page opens in your browser, then run the command again. |
| The black window says `'curl' is not recognized` | Your Windows 10 is older than version 1803 (2018). Install Windows updates, or use the shared folder. |
| Nothing happens, or the command is blocked | Your organisation may block commands on managed laptops: ask IT to use the admin method, or use the shared folder. |
| No **Check Document** button after restarting Word | Make sure every Word window was closed (check the taskbar), then open Word again. In a narrow Word window the button can be folded into a **TidyCheck** group button at the right end of the *Home* tab. |
| The panel stays blank or shows an error | Check your internet connection, then open the TidyCheck web page in a browser. If it doesn't load, the site is down – ask whoever gave you the link. |
| "This version of Word is too old" | TidyCheck needs Word 2019, Word 2021 or Microsoft 365. |
| Some checks say "skipped" | Word didn't give the add-in the full document details (this can happen with protected documents). Headings are still checked. |

## Removing TidyCheck

On the TidyCheck page open **Remove TidyCheck**, copy the command and run it the same way
(**Windows key + R**, **Ctrl + V**, **Enter**), then restart Word. The command is:

```
cmd /v /k reg delete HKCU\Software\Microsoft\Office\16.0\WEF\Developer /f /v TidyCheck >nul && del "!APPDATA!\TidyCheck.xml" && echo TidyCheck is removed. Close Word and open it again.
```

If you used the shared folder: **Home** → **Add-ins** → **More Add-ins** → **MY ADD-INS**, right-click
*TidyCheck* → **Remove**, then remove the folder in Trust Center → Trusted Add-in Catalogs.
