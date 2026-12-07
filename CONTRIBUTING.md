# Contributing to PSTConverter

Thank you for helping. This page explains how to set up, make a change and
send it to us.


## Set up

1. Install the .NET 10 SDK.
2. Clone the repository.
3. Build and test it:

   ```
   dotnet build PSTConverter.sln -c Release
   dotnet test PSTConverter.sln -c Release
   ```

All tests should pass in about a second. They don't need a network
connection or a screen.


## Where things are

- `src/PSTConverter.Core`: the conversion itself, shared by both apps.
  - `Mailbox.cs`: finds the files and folders to convert.
  - `MailReader.cs`: reads emails, and summarises files for the preview.
  - `PimReader.cs`: splits .vcf and .ics files into single entries.
  - `MailConverter.cs`: runs a conversion and reports on each folder.
  - `PstOutputWriter.cs` and `FileOutputWriter.cs`: write each format.
- `src/PSTConverter`: the command line.
  - `Cli.cs`: help text, the folder prompt, messages and exit codes.
  - `ArgumentParser.cs`: reads the command-line options.
- `src/PSTConverter.Desktop`: the desktop app.
  - `MainViewModel.cs`: everything the window does, testable without a
    screen. `FolderNode.cs` is one folder in the tree.
  - `MainWindow.axaml`: the window layout.
- `tests/PSTConverter.Tests`: the tests.
- `packaging/`: builds the Linux .deb and the macOS .app.
- `.github/workflows`: CI, builds and releases, and the dependency audit.
- `.github/dependabot.yml`: weekly package updates.


## Make a change

1. Create a branch from master.
2. Make your change.
3. Add or update tests for it. Tests should:
   - make their files in a temporary folder (use `TempDirectory`);
   - create small emails in code, not add real email files;
   - check the .pst by reading it back with `Pst.Messages` or `Pst.Describe`;
   - never use the network.
4. Run the tests and the style check:

   ```
   dotnet test PSTConverter.sln -c Release
   dotnet format PSTConverter.sln --verify-no-changes
   ```

   If the style check fails, run `dotnet format PSTConverter.sln` to fix it.
5. Open a pull request. CI runs the tests on Windows, Linux and macOS.


## Writing style

- Use British English: licence (noun), organisation, colour.
- Messages to users say what happened and what to do next. For example:
  "The folder X doesn't exist. Check the path and try again."
- Never show users a stack trace or error code.
- Put one short line at the top of each important class: its purpose and
  any key technical detail. Don't name authors in comments.
- Don't add comments anywhere else in the code. Choose clear names instead.
- The desktop app uses the system font and the standard theme. Keep it
  plain and quick to start.


## Commit messages

Use this format:

```
feat(cli): add a --quiet option

- Add a --quiet option that hides progress lines
- Show skipped files and the summary even when quiet
```

- First line: `type(scope): summary`, in lower case, under 72 characters,
  with no full stop. Common types are feat, fix, docs, test, ci and chore.
- Then a blank line and a short list of what changed. Start each line with
  a verb such as Add, Fix or Remove.


## Packages

- Dependabot opens update pull requests every Monday. Check that CI passes
  before you merge one.
- For a PstBuilder, MimeKit or MsgReader update, also convert a real folder
  of mail and open the .pst in Outlook, because conversions can change
  between versions.
- PstBuilder.Eml is built against MimeKit 4, but MsgKit and our code use
  MimeKit 5. Their types clash, so MimeKit 4 is referenced with
  `ExcludeAssets="compile"`: it ships for PstBuilder to use at run time, and
  we compile only against MimeKit 5. For the same reason, PstOutputWriter
  calls PstBuilder's `byte[]` overload through reflection. Keep both until
  PstBuilder moves to MimeKit 5.
- Only add packages with an open-source licence. PSTConverter must not
  depend on paid or licensed packages.
- Don't add a package with a known security problem. The dependency audit
  will fail if you do.


## Private mail

- Never commit real email. The .gitignore file blocks `*.pst` files, but
  check before you commit.
- If you find a security problem, don't open a public issue. Contact the
  maintainer privately through their GitHub profile.


## Make a release

Only maintainers make releases.

1. Make sure CI passes on master.
2. Push a version tag, for example:

   ```
   git tag v1.2.0
   git push origin v1.2.0
   ```

3. The Build and release workflow builds every target and publishes the
   GitHub release.


## Licence

By contributing, you agree that your work is shared under the
[MIT licence](LICENSE).
