# Installing Thesis Linter in Word

Thesis Linter adds a **Check Thesis** button to Word's **Home** tab. It opens a panel on the right that
lists problems in your document (headings, figure and table captions, styles) and jumps to each one when you
click it.

**You need:** Word for Microsoft 365 (or Word 2019 or newer) on Windows, and an internet connection
when Word starts. The installation takes about 5 minutes and only has to be done once.

Your document never leaves your computer: the panel runs inside Word and only downloads the add-in itself
from its website.

---

## Step 1 – Download the add-in file

1. Open the Thesis Linter page you were given (it looks like `https://<name>.github.io/thesis-linter/`).
2. Click **Download manifest.xml**. If the browser shows a page full of text instead, right-click the button
   and choose **Save link as…**.
3. You now have a file called **thesis-linter-manifest.xml** (usually in your *Downloads* folder).

> *Screenshot: the Thesis Linter web page with a blue "Download manifest.xml" button and two short steps below it.*

Then choose **one** of the three ways below. **A** is the normal way. If you can't share a folder on your
laptop (common on university or company laptops), use **C**. **B** is for IT administrators.

---

## A. Shared folder (recommended)

### A1. Make a folder for the add-in and share it

1. Open File Explorer and create a new folder, for example **Documents\Thesis Linter**.
2. Move **thesis-linter-manifest.xml** into that folder.
3. Right-click the folder → **Properties** → **Sharing** tab → **Share…**
4. Your own name is already in the list. Click **Share**, then **Done**.
5. Back in the **Sharing** tab, look at **Network Path**. It looks like `\\YOUR-LAPTOP\Thesis Linter`.
   Select it and copy it (Ctrl+C).

> *Screenshot: the folder's Properties window, Sharing tab. Under "Network File and Folder Sharing" it shows
> "Thesis Linter – Shared" and "Network Path: \\YOUR-LAPTOP\Thesis Linter", with a "Share…" button below.*

If the **Share…** button is greyed out or Windows asks for an administrator password, you don't have
permission to share folders on this laptop: use **C** instead (or ask your IT department for help with A).

### A2. Tell Word to trust that folder

1. Start Word and open any document (or a blank one).
2. **File** → **Options** → **Trust Center** → **Trust Center Settings…** → **Trusted Add-in Catalogs**.
3. In **Catalog Url**, paste the network path you copied (`\\YOUR-LAPTOP\Thesis Linter`) and click
   **Add catalog**.
4. In the list, tick **Show in Menu** next to the path.
5. Click **OK**, then **OK** again.
6. **Close Word completely** (all Word windows) and start it again.

> *Screenshot: the Trust Center window with "Trusted Add-in Catalogs" selected on the left. The "Catalog Url"
> box contains \\YOUR-LAPTOP\Thesis Linter, and the table below lists that path with the "Show in Menu" box ticked.*

### A3. Add Thesis Linter to Word

1. In Word, on the **Home** tab, click **Add-ins** (on the right), then **More Add-ins**.
   In some versions it is **Insert** → **Get Add-ins** or **My Add-ins**.
2. In the window that opens, click **SHARED FOLDER** at the top.
3. Click **Thesis Linter**, then **Add**.

> *Screenshot: the "Office Add-ins" window with three tabs at the top (MY ADD-INS, ADMIN MANAGED, SHARED FOLDER).
> SHARED FOLDER is selected and shows one tile, "Thesis Linter", with a page-and-green-tick icon.*

The **Check Thesis** button now appears at the right end of the **Home** tab (group *Thesis Linter*).
It stays there the next time you start Word.

---

## B. Microsoft 365 admin (for IT administrators)

An administrator of your organisation's Microsoft 365 can install the add-in for you (or for a group)
without any of the steps above:

1. Go to the **Microsoft 365 admin center** → **Settings** → **Integrated apps** → **Upload custom apps**.
2. Choose **Office Add-in**, then either upload **thesis-linter-manifest.xml** or give the link to
   the manifest (`https://<name>.github.io/thesis-linter/manifest.xml`).
3. Assign the users, accept the permissions (*read and write document*) and **Deploy**.

It can take a few hours (up to 24) until the button appears in Word for the assigned users.

---

## C. Without sharing a folder (one computer, no administrator rights)

This uses the same mechanism developers use to load add-ins. It works for your Windows account only.

1. Create the folder **Documents\Thesis Linter** and move **thesis-linter-manifest.xml** into it.
2. Close Word.
3. Press **Windows key + R**, type `cmd` and press Enter. A black window opens.
4. Copy this whole line, paste it into the black window (right-click pastes) and press Enter:

   ```
   reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v db91cef1-09f9-464b-81ce-2ba8865eec0f /t REG_SZ /d "%USERPROFILE%\Documents\Thesis Linter\thesis-linter-manifest.xml" /f
   ```

   It should answer *The operation completed successfully.* Close the window.
5. Start Word. The **Check Thesis** button appears on the **Home** tab.

If your Documents folder is in OneDrive, the path is different: put the file in `C:\Thesis Linter` instead and
use `/d "C:\Thesis Linter\thesis-linter-manifest.xml"` in the command.

To remove it again: run the same kind of command with `reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v db91cef1-09f9-464b-81ce-2ba8865eec0f /f`.

---

## Using it

1. Open your thesis and click **Home** → **Check Thesis**. The panel opens on the right.
2. Click **Run check**. A 150-page thesis takes about a second.
3. The problems are grouped by type, with counts for **errors**, **warnings** and **info** at the top
   (click a count to hide or show that kind).
4. **Click a problem** and Word selects that place in the document. If you have edited the document
   in the meantime, the panel tells you so; click **Run again** to refresh the list.
5. To hide a problem you don't want to fix, click the crossed-out eye next to it. Hidden problems stay
   hidden for this document; click the **… ignored** button next to the counts to see them again.
6. The **Settings** tab lets you switch checks on and off, change how strict they are, choose your caption
   style and labels (for example *Figure* / *Table* or *Abbildung* / *Tabelle*) and the list of allowed styles.
   Settings are stored **inside the document** – save the document to keep them. Use **Export** / **Import**
   to copy your settings to another document.

> *Screenshot: Word with the thesis on the left and the Thesis Linter panel on the right. The panel shows
> "Run again", the counts "3 errors · 5 warnings · 1 info", and a list such as "Skipped heading level –
> Heading 3 comes right after Heading 1". The clicked heading is highlighted in the document.*

---

## Updates

- **Most updates are automatic.** The add-in is loaded from its website each time Word starts, so you get
  new versions without doing anything. Close and reopen Word to get an update immediately.
- **Sometimes you will be asked to replace the add-in file** (for example when the button or name changes).
  Download **manifest.xml** again from the web page and replace the old file in your *Thesis Linter* folder
  (keep the same file name), then restart Word.
- **If Word keeps showing an old version:** close Word, open File Explorer, paste
  `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\` into the address bar, delete everything in that folder,
  and start Word again. (This only clears Word's add-in cache; your documents are not affected.)

## Troubleshooting

| Problem | What to do |
| --- | --- |
| *SHARED FOLDER* is empty | Check that the path in Trust Center is exactly the network path, that **Show in Menu** is ticked, and that the .xml file is directly in that folder. Restart Word. |
| The panel stays blank or shows an error | Check your internet connection, then open the Thesis Linter web page in a browser. If it doesn't load, the site is down – ask whoever gave you the link. |
| "This version of Word is too old" | Thesis Linter needs Word 2019, Word 2021 or Microsoft 365. |
| Some checks say "skipped" | Word didn't give the add-in the full document details (this can happen with protected documents). Headings are still checked. |
| Remove the add-in | **Home** → **Add-ins** → **More Add-ins** → **MY ADD-INS**, right-click *Thesis Linter* → **Remove**. For A, also remove the folder in Trust Center → Trusted Add-in Catalogs. For C, run the `reg delete` command. |
