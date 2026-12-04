# Details and summary examples
 
`<details>` and `<summary>` are HTML tags, not Markdown syntax. GitHub and most Markdown viewers pass them through, and the browser draws them as a collapsible section: a small triangle beside the summary line, with the rest hidden until the reader clicks it.
 
Open this file on GitHub, or in a Markdown preview such as VS Code's, to see each example fold and unfold.
 
## 1. The basic form
 
The summary is the line that stays visible. Everything else inside `<details>` is hidden until the section is opened.
 
<details>
<summary>Click to show the answer</summary>
 
The answer is forty-two.
 
</details>
 
## 2. Open by default
 
Adding the `open` attribute starts the section unfolded. The reader can still close it.
 
<details open>
<summary>Release notes for 1.4.0</summary>
 
This section is already open when the page loads.
 
</details>
 
## 3. No summary
 
Without a `<summary>`, the browser supplies its own label, usually the word "Details".
 
<details>
 
This section has no summary line of its own.
 
</details>
 
## 4. Markdown inside
 
Markdown works inside the section as long as there is a blank line after the closing `</summary>` tag. This is the most common use in a README: hiding something long.
 
<details>
<summary>Full list of environment variables</summary>
 
| Variable | Default | Purpose |
| :--- | :---: | :--- |
| `TIDEWATCH_DEBOUNCE` | `100` | Milliseconds to wait after the last change |
| `TIDEWATCH_SHELL` | `/bin/sh` | Shell used to run the command |
| `TIDEWATCH_NO_COLOR` | *(unset)* | Turns off colored output |
 
Set any of these before starting the watcher:
 
```sh
export TIDEWATCH_DEBOUNCE=250
tidewatch . -- make test
```
 
- Values are read once, at startup.
- A flag on the command line **overrides** the variable.
 
</details>
 
## 5. Formatting in the summary
 
The summary line can carry inline formatting. Inline HTML is the safest choice there, because Markdown inside an HTML tag is not always processed.
 
<details>
<summary><b>Troubleshooting:</b> the command runs twice</summary>
 
Some editors save by writing a temporary file and renaming it. Raise the debounce to 200 ms or more.
 
</details>
 
<details>
<summary>Using <code>--ignore</code> with a glob</summary>
 
Quote the pattern so the shell does not expand it first: `--ignore "**/*.tmp"`.
 
</details>
 
## 6. Several in a row, as an FAQ
 
A run of collapsed sections is a common way to write a compact FAQ.
 
<details>
<summary>Does it work over a network share?</summary>
 
Mostly. Polling is used when native events are not available, which is slower.
 
</details>
 
<details>
<summary>Can I watch more than one folder?</summary>
 
Yes. Pass several paths before the `--`.
 
</details>
 
<details>
<summary>Is there a config file?</summary>
 
Yes, `tidewatch.toml` at the root of the project.
 
</details>
 
## 7. Nested sections
 
A section can hold another section.
 
<details>
<summary>Installation</summary>
 
Choose your platform.
 
<details>
<summary>macOS</summary>
 
```sh
brew install tidewatch
```
 
</details>
 
<details>
<summary>Windows</summary>
 
Download the installer from the releases page. Version 1.8 or later is needed for long paths.
 
</details>
 
</details>
 
## 8. Inside a list item
 
Indent the tags to the list item's text and the section belongs to that item.
 
1. Install the package.
2. Create a config file.
 
   <details>
   <summary>Show a sample config</summary>
 
```toml
[watch]
paths    = ["src", "tests"]
debounce = 250
```
 
   </details>
 
3. Start the watcher.
 
## 9. On one line
 
Short content is sometimes written without any blank lines. Only inline HTML is reliable in this form.
 
<details><summary>Spoiler</summary>The storm is described twice.</details>
 
## 10. Hiding a long log or stack trace
 
Bug reports use this to keep a long paste out of the way.
 
<details>
<summary>Build log (38 lines)</summary>
 
```
[10:02:11] change detected: src/main.rs
[10:02:11] running: cargo build
[10:02:14] error[E0425]: cannot find value `cfg` in this scope
[10:02:14] build failed with 1 error
```
 
</details>
 
## What a print layout has to decide
 
On a page there is nothing to click, so an importer has to choose one treatment:
 
- show the summary as a small heading or bold line and always print the content,
- print the summary only and leave the content out, or
- honor the `open` attribute: print the content only for sections marked open.
 
