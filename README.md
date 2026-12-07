# PSTConverter

PSTConverter puts your saved emails into one Outlook file.

It reads the .eml and .msg emails, .vcf contacts and .ics calendars in a
folder and writes them into a .pst file that you can open in Outlook. It can
also save them as .eml, .msg, web pages (.html) or mailbox files (.mbox).

It works on Windows, Linux and macOS. It comes as a desktop app and as a
command line. You don't need to install .NET or Outlook. It is free and open
source.


## Download

Go to the Releases page of this repository and download the file for your
computer:

- Windows: PSTConverter-<version>-win-x64.zip
- Windows on ARM: PSTConverter-<version>-win-arm64.zip
- Ubuntu or Debian: pstconverter_<version>_amd64.deb
- Other Linux: PSTConverter-<version>-linux-x64.tar.gz
- Mac with Apple chip (M1 or later): PSTConverter-<version>-osx-arm64.tar.gz
- Mac with Intel chip: PSTConverter-<version>-osx-x64.tar.gz

Each release also has SHA256SUMS.txt. Use it to check that your download is
complete.


## Install

Windows:

1. Unzip the file.
2. Double-click PSTConverterDesktop.exe to open the app.

Ubuntu or Debian:

```
sudo apt install ./pstconverter_<version>_amd64.deb
```

Open PSTConverter from your applications menu, or run `pstconverter` in a
terminal.

macOS:

1. Unpack the file.
2. Move PSTConverter.app to your Applications folder.
3. The first time, right-click the app and choose Open. macOS asks because
   the app is not from the App Store.

Other Linux:

```
tar -xzf PSTConverter-<version>-linux-x64.tar.gz
./PSTConverterDesktop
```


## Use the desktop app

1. Click "Choose folder" and pick the folder with your emails.
2. On the left, you see the folder and its subfolders with how many files
   each holds. Untick any folder you don't want to convert. Unticking a
   folder also unticks the folders inside it.
3. Click a folder to list its emails. Click an email to read it below the
   list.
4. Under "Save as", choose what to make:
   - Outlook data file (.pst)
   - Email files (.eml)
   - Outlook messages (.msg)
   - Web pages (.html)
   - Mailbox files (.mbox)
5. Check where to save. The app suggests a place next to your folder.
6. For a .pst file, tick "Split the .pst every" to make several smaller
   files, for example one every 2 GB.
7. Click Convert. You can cancel at any time; nothing is saved if you do.
8. When it finishes, the Results tab shows, for each folder, how many files
   were found and how many were saved. Click "Show in folder" to find them.

If a file can't be read, the app skips it, lists it under Results, and
carries on with the rest.

## Use the command line

```
PSTConverter <folder> [options]
```

On Ubuntu or Debian the command is `pstconverter`.

Examples:

```
PSTConverter ~/Mail/Notifications
PSTConverter ~/Mail --list
PSTConverter ~/Mail --only Inbox --only "Clients/2026" --split 2GB
PSTConverter "C:\Users\me\Desktop\Notifications" --format html -o "D:\Backup\Notifications"
```

By default the output is saved next to your folder and has the same name.
For example, the folder Notifications becomes Notifications.pst, or the
folder Notifications-html for web pages.

Options:

- `-t`, `--format <name>`: what to make: `pst` (the default), `eml`, `msg`,
  `html` or `mbox`.
- `-o`, `--output <path>`: where to save. A .pst file, or a folder for the
  other formats.
- `-f`, `--folder <name>`: the top folder name inside the .pst or .mbox. The
  default is your folder's name. Use a slash to nest folders, such as
  `Archive/2024`.
- `-r`, `--recursive`: also convert subfolders. They become folders in the
  output.
- `--only <folder>`: convert only this subfolder and the folders inside it.
  Repeat it to choose more than one.
- `-l`, `--list`: show each folder and how many files it holds, then stop.
- `-s`, `--split <size>`: start a new .pst file at this size, such as `1GB`
  or `500MB`.
- `--overwrite`: replace an existing .pst file, or save into a folder that
  already has files in it. Without this, PSTConverter stops so it doesn't
  delete your work.
- `-q`, `--quiet`: show only skipped files and the summary.
- `-v`, `--version`: show the version.
- `-h`, `--help`: show help.

If you start the command line with no options, it asks for your folder.

When several folders are converted, it ends with a table of how many files
each folder had and how many were saved.

When it finishes, it returns one of these exit codes:

- 0: every file was converted.
- 1: nothing was converted. The message tells you why.
- 2: some files were converted and some were skipped.

## What gets converted

Emails (.eml and .msg):

- Subject, sender, recipients (To, Cc and Bcc) and dates.
- Plain text and HTML bodies.
- Attachments, including pictures inside the email.
- Emails attached to .msg files, kept as attachments.

Contacts (.vcf) and calendars (.ics):

- Each contact, event and task becomes its own item in the .pst.
- A folder with only contacts becomes a Contacts folder in Outlook, and a
  folder with only events becomes a Calendar folder.
- In a folder that also has emails, contacts go into a Contacts subfolder
  and events into a Calendar subfolder.
- Tasks go into a Tasks subfolder.
- For the other formats, .vcf and .ics files are copied as they are.

Each format:

- .pst: one Outlook file with your folders inside it. One .pst holds up to
  about 3.4 GB. Bigger conversions are split into numbered files, such as
  Mail.pst and Mail-002.pst.
- .eml and .msg: one file per email, in folders like your original ones.
  Files already in the chosen format are copied unchanged.
- .html: one web page per email, with its attachments in a folder beside
  it. The pages don't run scripts or load pictures from the internet.
- .mbox: one mailbox file per folder, which Thunderbird and Apple Mail can
  import.

## Build from source

You need the .NET 10 SDK.

```
dotnet build PSTConverter.sln -c Release
dotnet run --project src/PSTConverter.Desktop
dotnet run --project src/PSTConverter -- <folder>
```

To make single program files for one system:

```
dotnet publish src/PSTConverter.Desktop -c Release -r linux-x64 -o publish
dotnet publish src/PSTConverter -c Release -r linux-x64 -o publish
```

Replace `linux-x64` with `win-x64`, `osx-arm64` or another target.


## Run the tests

```
dotnet test PSTConverter.sln -c Release
```

The tests make small emails in a temporary folder, convert them, and read
the .pst file back with a separate reader. They don't need a network
connection or a screen, and they take about a second.

To check the code style:

```
dotnet format PSTConverter.sln --verify-no-changes
```


## Automatic checks (GitHub Actions)

- CI: on every push and pull request, checks code style and runs the
  tests on Windows, Linux and macOS.
- Build and release: on every push to master, builds both apps for all
  six targets and tests the command line on Windows, Linux and Mac. You can
  download the builds from the run's page.
- Dependency audit: checks for packages with known security problems on
  each pull request that changes packages, and every Monday. If the Monday
  check fails, it opens an issue.
- Dependabot: opens pull requests every Monday to update packages, GitHub
  Actions and the .NET SDK.


## Make a release

1. Make sure CI passes on master.
2. Create and push a version tag:

   ```
   git tag v1.0.0
   git push origin v1.0.0
   ```

3. The Build and release workflow builds every target and publishes a
   GitHub release with all files and SHA256SUMS.txt.

A tag with a dash, such as v1.1.0-beta.1, makes a pre-release.


## Built with

All of these are open source:

- PstBuilder (MIT) writes the .pst file.
- MimeKit (MIT) reads and writes .eml files.
- MsgReader (MIT) reads .msg files.
- MsgKit (MIT) writes .msg files.
- Avalonia (MIT) draws the desktop app.


## Contributing

Want to help? Read [CONTRIBUTING.md](CONTRIBUTING.md). It explains how to
set up, run the tests and send a pull request.


## Licence

PSTConverter is free and open source under the [MIT licence](LICENSE).
