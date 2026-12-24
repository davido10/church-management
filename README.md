# Church Events

A simple church event manager built with Google Apps Script. Create, edit, and delete events in a small web app; event data is stored in a Google Sheet that the app creates automatically.

## Features

- Add, edit, and delete events with a name, date, time, location, and details
- See the upcoming schedule and event counts
- Open the connected Google Sheet to view or manage the underlying data
- Responsive layout for desktop and mobile

## Deploy your app

1. Open [Google Apps Script](https://script.google.com/) and create a new project.
2. Replace the contents of `Code.gs` with this repository's `Code.gs` file.
3. Add an HTML file named `Index` and paste in this repository's `Index.html` file.
4. Select **Deploy → New deployment**, choose **Web app**, and set **Execute as** to your account.
5. Choose who can access the app. For church event data, restrict access to the intended church members or your organization where possible.
6. Deploy, authorize the requested Google Sheets access, and open the web app URL.

The first time the app loads, it creates a **Church Event Schedule** spreadsheet in the account that deployed the app. Use **Open Google Sheet** in the app to access it. The web app runs with the deployer's permissions, so choose an access setting appropriate for the data and share the spreadsheet only with people who should manage it.

## Local repository

This repository contains the Apps Script source files. To update a deployed app, copy the changed files into its Apps Script project and create a new deployment version.
