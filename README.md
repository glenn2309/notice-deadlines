# Notice deadlines: Outlook add-in

Works out contract notice deadlines from the date you became aware of an issue, and adds them to your Outlook calendar. Built by NQ Project Services for Terranovus Civil.

Live at https://glenn2309.github.io/notice-deadlines/taskpane.html (served by GitHub Pages from this branch).

## Files

- `taskpane.html`, `app.js`, `app.css`: the add-in panel
- `data/contracts.json`: the contract list, and the email address for new-contract requests
- `data/contracts/<number>.json`: time limits for each contract
- `data/holidays.json`: Queensland public holidays (update each year)
- `assets/`: icons and logo

The `manifest.xml` that installs the add-in in Outlook is kept outside this repository.

A guide only, not legal advice.
