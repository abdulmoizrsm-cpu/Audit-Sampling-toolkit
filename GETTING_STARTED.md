# Getting started: put this project on GitHub (no coding needed)

This guide takes you from the downloaded zip file to a public GitHub project with a working website. Allow about 20 minutes.

## 1. Unzip the project

Unzip `audit-sampling-toolkit.zip`. You get a folder called `audit-sampling-toolkit` that contains `README.md`, `LICENSE`, `docs`, `src`, `tests`, `examples` and so on.

## 2. Create the repository

1. Sign in at https://github.com.
2. Click the **+** at the top right, then **New repository**.
3. Repository name: `audit-sampling-toolkit`
4. Description: `Plan, select and evaluate audit samples (MUS, random, systematic) with Excel working papers`
5. Choose **Public**.
6. Leave every "Initialize" box **unticked**. The project already has a README, licence and .gitignore.
7. Click **Create repository**.

## 3. Upload the files

1. On the new, empty repository page, click the link **uploading an existing file**.
2. Open the unzipped `audit-sampling-toolkit` folder on your computer, select **everything inside it** (not the folder itself), and drag it onto the GitHub page. Chrome and Edge keep the sub-folders.
3. Wait until every file is listed. In the box at the bottom, write `First version` and click **Commit changes**.
4. Check the repository page now shows the `docs`, `src`, `tests` and `examples` folders and the README text.

### The hidden `.github` folder

Your computer may hide the `.github` folder, so it may not have uploaded. It runs the automatic tests. To add it by hand:

1. In the repository, click **Add file → Create new file**.
2. In the name box type `.github/workflows/tests.yml`. Typing each `/` creates a folder.
3. Copy the text of `tests.yml` from the zip (open it with Notepad) and paste it in.
4. Click **Commit changes**.

Then open the **Actions** tab. A green tick means all tests passed.

## 4. Turn on the website (GitHub Pages)

1. In the repository, go to **Settings → Pages**.
2. Under **Build and deployment**, set Source to **Deploy from a branch**.
3. Branch: **main**, folder: **/docs**. Click **Save**.
4. After a minute or two, the page shows your site address:
   `https://YOUR-USERNAME.github.io/audit-sampling-toolkit/`
5. Open it. That is the web app, live for anyone.
6. Edit `README.md` (pencil icon) and replace `<your-username>` with your GitHub username in the two places it appears.

## 5. Make the project easy to find

On the repository's main page, click the **gear** next to "About":

- Website: tick **Use your GitHub Pages website**
- Topics: `audit`, `auditing`, `accounting`, `sampling`, `monetary-unit-sampling`, `excel`, `python`, `isa-530`

## 6. Keep it alive

Open-source projects are judged by steady, real activity. Small, regular improvements count. Ideas for next versions are listed under "Contributing" in the README. Examples:

- attribute sampling for tests of controls
- stratified sampling
- an Urdu or Arabic version of the web app

Share the website link with audit colleagues, on LinkedIn, and in your Upwork portfolio. Ask users to report problems under **Issues**. Answering them and fixing them is exactly the activity that builds a maintainer's track record.
