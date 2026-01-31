## Command-Line Options for VBA-edit Executable Modules

| Module | Command | Option | Short | Scope | Description |
|--------|---------|--------|-------|-------|-------------|
| **All modules** | **All commands** | `--help` | `-h` | Global | Show help message and exit (auto-generated) |
| All modules | All commands | `--version` | | Global | Show version information and exit |
| All modules | All commands | `--conf` / `--config` | | Global | Path to configuration file (TOML format) |
| All modules | All commands | `--file` | `-f` | Global | Path to Office document |
| All modules | All commands | `--vba-directory` | | Global | Directory to export/import VBA files |
| All modules | All commands | `--verbose` | `-v` | Global | Enable verbose logging output |
| All modules | All commands | `--logfile` | `-l` | Global | Enable logging to file |
| All modules | edit/import/export | `--rubberduck-folders` | | edit/import/export | Organize folders per RubberduckVBA @Folder annotations |
| All modules | edit/import/export | `--open-folder` | | edit/import/export | Open export directory in file explorer after export |
| All modules | edit/import/export | `--encoding` | `-e` | edit/import/export | Encoding for reading/writing VBA files |
| All modules | edit/import/export | `--detect-encoding` | `-d` | edit/import/export | Auto-detect file encoding for VBA files |
| All modules | edit/import/export | `--save-headers` | | edit/import/export | Save VBA component headers to separate .header files |
| All modules | edit/import/export | `--in-file-headers` | | edit/import/export | Include VBA headers directly in code files |
| All modules | export only | `--save-metadata` | `-m` | export only | Save metadata file with character encoding information |
| **excel-vba** | edit/import/export | `--xlwings` | `-x` | Excel-specific | Use wrapper for xlwings vba commands |
| excel-vba | edit/import/export | `--pq-directory` | | Excel-specific | Directory to export PowerQuery M files (Excel only) |


The architecture uses a centralized argument system in `cli_common.py` with functions like `add_common_arguments`, `add_encoding_arguments`, etc., that are applied consistently across all modules through the `OfficeVBACLI` class.

### Module Names

The project provides these executable modules:

- `excel-vba` - Excel VBA operations
- `word-vba` - Word VBA operations  
- `access-vba` - Access VBA operations
- `powerpoint-vba` - PowerPoint VBA operations

### Command Structure

All executable modules support the same four commands:

- `edit` - Keep VBA code synchronized between Office document and filesystem
- `import` - Import VBA code from filesystem to Office document  
- `export` - Export VBA code from Office document to filesystem
- `check` - Check if Office document contains VBA code (no additional options)

### Command Options

1. **General module options** (`--version`) is/are available on top command level for all modules, but not at command level. (?)

1. **General module options** (`--help`) is/are available on top command level for all modules, and at each command level.
    - **Mutually exclusive options**: `--help` and `--version` cannot be used together

1. **Command level options** (`--logfile`, `--verbose`) is/are available for all commands

1. **Command Groups** (`edit`, `import`, `export`) belong to the manipulation command group, (`check`) belongs to a group of its own

1. **Manipulation command group specific options** (`--conf`, `--file`, `--vba-directory`, `--encoding`, `--detect-encoding`) are only available to the manipulation command group.

    - **Mutually exclusive options**: `--encoding` and `--detect-encoding` cannot be used together; `--save-headers` and `--in-file-headers` cannot be used together.

    1. **Restrictions on command options**

        1. **Module-specific restrictions**
            - **Excel-specific options** (`--xlwings`) are only available with the `excel-vba` module.

        1. **Command-specific restrictions**

            - **Export-only options**:
                `--save-metadata` is only available to the `export` command.
                `--open-folder` is only available to the `export` command.


### Example Help output structure

`--help` output for different levels:

#### 1. Module-Level Help (e.g. `excel-vba --help`)

```
Usage: excel-vba [--help | --version]
       excel-vba COMMAND [OPTIONS]

Excel VBA code export/import/synchronization tool

Commands:
  edit      Keep VBA code synchronized between Office document and filesystem
  import    Import VBA code from filesystem to Office document
  export    Export VBA code from Office document to filesystem
  check     Check if Office document contains VBA code

Options:
  -h, --help     Show this help message and exit

Use 'excel-vba COMMAND --help' for more information on a specific command.
```

### 2. Check Command Help (`excel-vba check --help`)

```
Usage: excel-vba check [OPTIONS]

Check if 'Trust access to the VBA project object model' is enabled in MS Excel

Common Options:
  -v, --verbose                Enable verbose logging output
  -l, --logfile                Enable logging to file
  -h, --help                   Show this help message and exit
```

### 3. Manipulation Command Help (`excel-vba export --help`)

```
Usage: excel-vba export [OPTIONS]

Export VBA code from Office document to filesystem

Required Options:
  -f, --file FILE              Path to Office document
  --vba-directory DIR          Directory to export VBA files

Configuration:
  --conf, --config FILE        Path to configuration file (TOML format)

Encoding Options (mutually exclusive):
  -e, --encoding ENCODING      Encoding for writing VBA files
  -d, --detect-encoding        Auto-detect file encoding for VBA files

Header Options (mutually exclusive):
  --save-headers               Save VBA component headers to separate .header files
  --in-file-headers            Include VBA headers directly in code files

Export Options:
  -m, --save-metadata          Save metadata file with character encoding information
  --rubberduck-folders         Organize folders per RubberduckVBA @Folder annotations
  --open-folder                Open export directory in file explorer after export

Excel-Specific Options:
  -x, --xlwings                Use wrapper for xlwings vba commands

Common Options:
  -v, --verbose                Enable verbose logging output
  -l, --logfile                Enable logging to file
  -h, --help                   Show this help message and exit

Examples:
  excel-vba export -f document.xlsm --vba-directory src/vba
  excel-vba export -f document.xlsm --vba-directory src/vba --detect-encoding --save-metadata
  excel-vba export --config myconfig.toml
```

or alternatively

```
Usage: excel-vba export [OPTIONS]

Export VBA code from Office document to filesystem

excel-vba export
    --file FILE | -f FILE
    --vba-directory DIR
    [--conf FILE | --config FILE]
    [--encoding ENCODING | -e ENCODING | --detect-encoding | -d]
    [--save-headers | --in-file-headers]
    [--rubberduck-folders]
    [--xlwings | -x]
    [--pq-directory DIR]
    [--verbose | -v]
    [--logfile | -l]
    [--help | -h]
    {export: [--save-metadata | -m] [--open-folder]}

Required Options:
  -f, --file FILE              Path to Office document
  --vba-directory DIR          Directory to export VBA files

Configuration:
  --conf, --config FILE        Path to configuration file (TOML format)

Encoding Options (mutually exclusive):
  -e, --encoding ENCODING      Encoding for writing VBA files
  -d, --detect-encoding        Auto-detect file encoding for VBA files

Header Options (mutually exclusive):
  --save-headers               Save VBA component headers to separate .header files
  --in-file-headers            Include VBA headers directly in code files

Export Options:
  -m, --save-metadata          Save metadata file with character encoding information
  --rubberduck-folders         Organize folders per RubberduckVBA @Folder annotations
  --open-folder                Open export directory in file explorer after export

Excel-Specific Options:
  -x, --xlwings                Use wrapper for xlwings vba commands

Common Options:
  -v, --verbose                Enable verbose logging output
  -l, --logfile                Enable logging to file
  -h, --help                   Show this help message and exit

Examples:
  excel-vba export -f document.xlsm --vba-directory src/vba
  excel-vba export -f document.xlsm --vba-directory src/vba --detect-encoding --save-metadata
  excel-vba export --config myconfig.toml    
```

### 4. Import Command Help (`excel-vba import --help`)

```
Usage: excel-vba import [OPTIONS]

Import VBA code from filesystem to Office document

Required Options:
  -f, --file FILE              Path to Office document
  --vba-directory DIR          Directory containing VBA files to import

Configuration:
  --conf, --config FILE        Path to configuration file (TOML format)

Encoding Options (mutually exclusive):
  -e, --encoding ENCODING      Encoding for reading VBA files
  -d, --detect-encoding        Auto-detect file encoding for VBA files

Header Options (mutually exclusive):
  --save-headers               Read VBA component headers from separate .header files
  --in-file-headers            Read VBA headers from within code files

Import Options:
  --rubberduck-folders         Organize folders per RubberduckVBA @Folder annotations

Excel-Specific Options:
  -x, --xlwings                Use wrapper for xlwings vba commands

Common Options:
  -v, --verbose                Enable verbose logging output
  -l, --logfile                Enable logging to file
  -h, --help                   Show this help message and exit
```

