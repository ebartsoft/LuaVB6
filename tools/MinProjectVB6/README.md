# MinProjectVB6

A VB6 tool that turns a `.vbp` project into a single-module "min" version:
every `.bas` module is concatenated into one standard module, and the project
file is rewritten to reference only that module.

Forms, classes, controls, resources and references are left alone. The output
is written next to the source project, so their relative paths keep working.

## Build

From this folder:

```powershell
& "<path-to-vb6>\Vb6.exe" /make MinProject.vbp
```

The project is a Standard EXE with `Sub Main` as its startup object.

## Run

GUI:

```powershell
MinProject.exe
```

Command line:

```text
MinProject.exe <project.vbp> [/out <output.vbp>] [/strict] [/force] [/quiet]
```

| Option | Meaning |
|---|---|
| `/out <path>` | output `.vbp`; must be in the same folder as the source |
| `/strict` | cancel on every non-identical private collision instead of renaming |
| `/force` | overwrite existing output, keeping a `.bak` copy |
| `/quiet` | suppress the success log (conflicts are still reported) |

Paths containing spaces must be quoted.

The CLI also writes `minproject.log` next to the output. If an unexpected
runtime error occurs, it is written to `error.txt` beside the executable
instead of opening a modal dialog.

## Output

For `Foo.vbp`:

```text
Foo_min.vbp        project file
mFoo_min.bas       merged module
```

The combined module is named `mFoo_min` so it cannot collide with the project
name. The project keeps its original references, forms, classes and compile
settings; `Name` and `ExeName32` get the `_min` suffix.

`DefaultOutVbp` strips an existing `_min` before adding it again, so running
the tool on `Foo_min.vbp` produces `Foo_min.vbp`, not `Foo_min_min.vbp`.

## Merge rules

- `Attribute VB_Name` lines are dropped; one generated header is emitted.
- `Option Explicit` must be present in every module. One copy is emitted.
- `Option Base`, `Option Compare` and `Option Private Module` are emitted only
  when every module agrees.
- `#Const` definitions are hoisted to the top. A `#Const` that is defined in
  one module and referenced from another is a conflict, because its scope
  would change.
- All module-level declarations are emitted before any procedure, preserving
  the original module order.
- A procedure whose first line is inside a conditional-compilation block is a
  conflict; splitting it would break the block.

## Collisions

The scanner records module-level `Sub`, `Function`, `Property`, `Declare`,
`Const`, `Dim`/`Private`/`Public` variables, `Type` and `Enum` names.

| Situation | Result |
|---|---|
| Identical `Declare` or `Const` in several modules | kept once |
| Same name declared in different `#If` branches of one module | ignored (alternatives) |
| Private collision | renamed in the owning module, e.g. `Foo_mParser` |
| One Public and one or more Private | the Private definitions are renamed |
| Two Public definitions | conflict |
| `Type` / `Enum` collision | conflict |
| `DefType`, mixed options, unbalanced `#If`, multiple `Sub Main` | conflict |
| Same `#Const` with different values | conflict |

A renamed `Declare` gets an explicit `Alias "<original name>"` so the Win32
entry point is unchanged.

Renaming is token-aware: string literals, comments, `#If`/`#Const` lines,
member accesses (`x.Foo`) and named arguments (`Foo:=1`) are not touched.

## Conflict output

Nothing is written when a conflict is found. The log lists the symbol and the
source module, and the process exits with code 2.

```text
CONFLICT: duplicate Public symbol: Foo
```

## Deliberate limits

- Only `.bas` modules are merged. Forms, classes and controls stay separate.
- Output must be in the same folder as the source `.vbp`.
- The tool does not evaluate `#If`; declarations in different branches of the
  same module are treated as alternatives and left untouched.
- A private `Type`/`Enum` collision is reported rather than renamed.
- The original files are never modified. `/force` only replaces the generated
  `_min` files, after copying them to `.bak`.

## Validation

The tool was tested against:

| Project | Result |
|---|---|
| `benchmarks\LuaPerf.vbp` | builds and runs |
| `32bit\Lua548VB6_32.vbp` | merged project builds; self-test 1407/0 |
| `64bit\Lua548VB6_64.vbp` | merged project builds; self-test 1494/0 |
