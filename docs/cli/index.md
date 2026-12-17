# CLI reference

Static command reference for the `ezxl` executable.

## 💻 Usage

```bash
ezxl [OPTIONS] COMMAND [ARGS]...
```

## ⚙️ Global options

| Option      | Short | Description                               |
| :---------- | :---- | :---------------------------------------- |
| `--help`    | `-h`  | Show the top-level help message and exit. |
| `--version` | `-v`  | Show the CLI version and exit.            |

## 📋 Commands

| Command | Description                                           |
| :------ | :---------------------------------------------------- |
| `docs`  | Open documentation for the installed package version. |

### `docs`

No command-specific options.

Opens `https://neuraaak.github.io/ezxl/<version>/` in the default browser,
where `<version>` comes from the installed package's `_version.py` module.
For example, ezxl 1.6.3 opens `https://neuraaak.github.io/ezxl/1.6.3/`,
rather than the documentation for a newer release under `latest`.
If no browser is available, the command prints the same versioned URL.
The matching documentation must have been published; the command does not
fall back to `latest` or `unreleased`.

## 🧪 Examples

```bash
ezxl --version
ezxl docs
```
