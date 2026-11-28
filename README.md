# Lua 5.4.8 for Visual Basic 6

A source-level port of **Lua 5.4.8** to **Visual Basic 6**, with two integer
profiles and optional DLL builds.

This is not a wrapper around a C library. The lexer, parser, code generator,
virtual machine, garbage collector, coroutines, standard libraries,
`package`/`require`, debug hooks and bytecode dumper/undumper are all translated
into VB6 standard modules, one module per C translation unit plus a small set
of support modules.

- **32-bit profile** -- `lua_Integer` is a 32-bit `Long`, matching the
  `LUA_INT_INT` C configuration.
- **64-bit profile** -- `lua_Integer` is a true signed 64-bit value, carried in
  a VB6 `Currency` and implemented by `mInt64.bas`.

Both profiles use `lua_Number = Double` and run as ordinary 32-bit Windows
programs. "64-bit profile" means the width of `lua_Integer`, not a 64-bit
process or a 64-bit address space; pointers and `size_t` remain 32-bit in both
profiles.

## Quick start

Clone the repository, then build and run the 32-bit profile:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 32 -Vb6 "<path-to-vb6>\Vb6.exe"
32bit\Lua548VB6.exe run samples\run\hello.lua
```

Build and run the 64-bit-integer profile:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 64 -Vb6 "<path-to-vb6>\Vb6.exe"
64bit\Lua548VB6_64.exe run samples\run\64bit.lua
```

See [Build](#build) for DLL targets, single-module builds and self-test
details.

---

## Philosophy

The project is a **transliteration**, not a reimplementation.

- Keep the C structure, function names, comments, algorithms and control flow.
  A reader who knows `lua-5.4.8/src` should recognize the VB6 code.
- Deviate only where VB6 has no equivalent: raw pointers, `size_t`,
  `setjmp`/`longjmp`, C function pointers, variadic functions, unsigned
  integers, and true 64-bit integers.
- Preserve C behavior, including overflow and wraparound, IEEE-754 `inf`/`nan`,
  signed zero, floor division and the exact Lua error messages.
- Keep the original 32-bit project and API stable. The 64-bit integer profile
  is a separate sub-project, not a breaking change to the 32-bit build.
- Treat tests and reference builds as executable specifications. Bytecode is
  compared with a reference `luac`; VM and library behavior is compared with a
  reference C Lua build.

The result is intended for education, legacy Windows environments, and
projects that need a Lua runtime in VB6 source form.

---

## Profiles

| | 32-bit | 64-bit |
|---|---|---|
| Folder | `32bit\` | `64bit\` |
| `lua_Integer` | 32-bit `Long` (`LUA_INT_INT`) | signed 64-bit, carried in `Currency` |
| `lua_Number` | `Double` | `Double` |
| Pointers / `size_t` | 32-bit | 32-bit |
| Process | 32-bit | 32-bit |
| Integer bytecode | 4-byte header field | 8-byte header field |
| Main EXE | `32bit\Lua548VB6.exe` | `64bit\Lua548VB6_64.exe` |
| DLL | `32bit\LUA.DLL` | `64bit\LUA.DLL` |
| Minimal EXE | `32bit\Lua548VB6_32_min.exe` | `64bit\Lua548VB6_64_min.exe` |

The two profiles produce **different bytecode** and are not interchangeable.
Use the matching compiler and runtime.

### 64-bit profile details

VB6 has no 64-bit integer type. The 64-bit profile uses a `Currency` as a raw
8-byte container: the low 32 bits are read from `MemGetLong(VarPtr(v))`, the
high 32 bits from `MemGetLong(VarPtr(v) + 4)`. The numeric value of the
`Currency` is not used. All arithmetic goes through `mInt64.bas`; native
`Currency` arithmetic is never used for Lua integers because VB6 scales it and
raises overflow at 64-bit boundaries.

The 64-bit profile adds explicit `...64` API entry points
(`lua_pushinteger64`, `lua_tointegerx64`, `lua_geti64`, `lua_rawgeti64`,
`lua_seti64`, `lua_rawseti64`, `luaL_checkinteger64`, `luaL_optinteger64`,
`luaL_len64`) and keeps the original 32-bit API as strict compatibility
shims. A 32-bit-API call that receives a value outside the signed 32-bit range
fails instead of silently truncating.

---

## Features

- Full Lua 5.4 compiler and interpreter: lexer, parser, constant folding,
  register allocation, code generation and the `OP_*` VM.
- Integer and floating-point arithmetic, bitwise operators, metamethods,
  `__close` and to-be-closed variables.
- Incremental and generational garbage collection, weak tables, ephemerons
  and finalizers (`__gc`).
- Coroutines, including yield across `pcall`/`xpcall`.
- Standard libraries: `base`, `package`, `coroutine`, `table`, `io`, `os`,
  `string`, `math`, `utf8`, `debug`.
- Dynamic loading through `package.loadlib`.
- Debug hooks (`call`, `return`, `line`, `count`, `tail call`) and
  `source:line:` error locations.
- `lua_dump` / `lua_load` bytecode support.
- Optional `...VB` convenience wrappers that accept VB6 `String` where the C
  API takes `const char *`.
- Single-module builds for embedding and distribution.
- DLL builds that export the Lua C API for VB6/FFI hosts.
- A release 32-bit configuration with constant-folded instruction decoding
  and native wrapping arithmetic.

The 64-bit profile additionally supports full-range integer literals,
wrapping arithmetic, logical shifts, 64-bit table keys, `math.maxinteger`,
`math.mininteger`, 64-bit `math.random`, `string.format` integer conversions,
`string.pack`/`string.unpack` (`j`, `J`, `i8`, `I8`, `i16`, `s8`, ...), and
64-bit `table.move`/`table.unpack`.

---

## Requirements

- Windows.
- Visual Basic 6.0 (`Vb6.exe`) to build. The VB6 IDE is 32-bit and is used for
  both profiles.
- PowerShell 5.1 for the build scripts.
- The standard VB6 runtime (`msvbvm60.dll`) to run the generated EXEs/DLLs.
  It is normally present on Windows or installed with VB6.
- No third-party runtime is required by the port itself. It uses the VB6
  runtime (`msvbvm60.dll`) and Win32. `msvcrt.dll` is loaded for C-style
  formatting, stdio and time; `ucrtbase.dll` is used only for C99 `snprintf`
  and has an `_snprintf` fallback.
- The benchmark's C reference `LUA.DLL` comes from
  [Lua4VB6](https://github.com/ebartsoft/Lua4VB6). Its MSVC runtime dependency
  (`vcruntime140.dll`) is included in
  `lua4vb6`.
- `Win32API.tlb` and `LUA.DEF` are included for the DLL projects.

A C compiler and the upstream C sources are not required to build or use the
port. They are only useful for independently re-verifying bytecode or behavior.

---

## Build

### 1. Get the source

```text
git clone <repository-url>
```

Work from the repository root in a PowerShell prompt.

### 2. Build a main profile

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 32 -Vb6 "<path-to-vb6>\Vb6.exe"
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 64 -Vb6 "<path-to-vb6>\Vb6.exe"
```

`-Profile 32` is the default. Pass `-Vb6` with the location of `Vb6.exe` on
your machine; the script's built-in default is environment-specific.

Expected results:

| Profile | Output | Self-test |
|---|---|---|
| 32-bit | `32bit\Lua548VB6.exe` | `1407 passed / 0 failed` |
| 64-bit | `64bit\Lua548VB6_64.exe` | `1494 passed / 0 failed` |

The self-test log is written next to the executable:

```text
32bit\selftest.log
64bit\selftest.log
```

To build without running the self-test:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 64 -Vb6 "<path-to-vb6>\Vb6.exe" -RunSelfTest 0
```

### 3. Build the DLL profiles

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 32dll -Vb6 "<path-to-vb6>\Vb6.exe"
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 64dll -Vb6 "<path-to-vb6>\Vb6.exe"
```

Outputs:

```text
32bit\LUA.DLL
64bit\LUA.DLL
```

DLL builds skip the self-test automatically. The DLL projects use
`Common.bas`, `Dummy.cls`, `LUA.DEF` and `Win32API.tlb`; these files are already
in the profile folders.

### 4. Build the minimal single-module profiles

First generate the merged module, then compile the generated project with VB6:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build-MinProject.ps1 -Profile 32
powershell -ExecutionPolicy Bypass -File tools\Build-MinProject.ps1 -Profile 64
```

Then build the generated project:

```powershell
& "<path-to-vb6>\Vb6.exe" /make "32bit\Lua548VB6_32_min.vbp"
& "<path-to-vb6>\Vb6.exe" /make "64bit\Lua548VB6_64_min.vbp"
```

The generated files are build artifacts and are checked in for convenience.
Re-run the generator after changing `src\` so they stay in sync. Do not edit
the generated `.bas` files by hand.

For an arbitrary `.vbp`, use the generic VB6 tool in `tools\MinProjectVB6\`:

```powershell
tools\MinProjectVB6\MinProject.exe "32bit\Lua548VB6_32.vbp" /out "32bit\Lua548VB6_32_all.vbp"
```

By default the output is `<name>_min.vbp` plus `m<name>_min.bas`, written next
to the source. Use `/out` to choose another name and `/force` to overwrite;
without `/force` the tool refuses to replace an existing file. It dedupes
identical declarations, renames private collisions inside their owning module
and cancels without writing on unresolvable conflicts. See
`tools\MinProjectVB6\README.md` for the conflict rules and CLI flags.

The checked-in `Lua548VB6_*_min.*` files come from the PowerShell generator
and omit `mMain.bas`; the generic tool includes every `.bas`, including the
CLI and self-test entry point.

### Build notes

- VB6 `/make` is sensitive to line endings. `Build.ps1` normalizes all text
  sources to CRLF before compiling.
- The build deletes stale output and sleeps briefly so VB6 cannot reuse an old
  compilation state.
- Build outputs, logs and VB6 workspace files (`*.vbw`) are ignored by Git.
- The checked-in `LUA.DLL` files are convenience binaries. Rebuilding a DLL
  profile overwrites the corresponding file.
- The 32-bit projects are native builds with integer overflow, array bounds
  and FP exception checks removed. `UnroundedFP=0` keeps float results
  deterministic.
- `32bit\src\mPlatform.bas` sets `#Const WRAP32 = 1` for release builds. Set
  it to `0` before pressing F5 in the VB6 IDE: p-code still raises on integer
  overflow. The self-test reports `w32: fast arithmetic enabled`, so a
  non-release build is visible in the log.

---

## Usage

### Command line

```text
Lua548VB6.exe run <script.lua> [args...]
Lua548VB6.exe compile <script.lua> [output.luac]
Lua548VB6.exe <script.lua> [output.luac]
Lua548VB6.exe
```

Examples:

```powershell
32bit\Lua548VB6.exe run samples\run\hello.lua
32bit\Lua548VB6.exe run samples\run\hello.lua alpha beta

64bit\Lua548VB6_64.exe run samples\run\hello.lua
64bit\Lua548VB6_64.exe run samples\run\64bit.lua
```

- `run` opens the standard libraries, builds the global `arg` table
  (`arg[0]` = script, `arg[1..n]` = arguments, `arg[-1]` = executable) and
  executes the chunk. Exit code is `0` on success and `1` on error.
- `compile` loads and dumps a chunk without running it. If no output path is
  given, the input extension is replaced with `.luac`.
- `run` can also be spelled `-r` or `--run`; `compile` can be spelled `-c` or
  `--compile`.
- With no arguments the executable runs its built-in self-test.

### Bytecode

Use the matching compiler for the profile:

```powershell
# 32-bit reference compiler (bundled)
tools\luac32.exe -o out32.luac samples\bytecode\sample.lua

# 64-bit compiler through the VB6 port
powershell -ExecutionPolicy Bypass -File tools\luac64.ps1 samples\bytecode64\sample64.lua out64.luac
```

`tools\luac64.ps1` wraps `64bit\Lua548VB6_64.exe compile`, so no C compiler is
needed. The 32-bit and 64-bit bytecode headers differ; keep each `.luac` with
its matching runtime.

### DLL usage

`LUA.DLL` exposes the Lua C API (`lua_*`, `luaL_*`) for VB6 and FFI hosts.
Both DLL projects include `Common.bas` for VB6 runtime startup; the 32-bit
project additionally calls `Common.StartVBRuntime` from `lua_newstate` under
the `ASDLL` conditional-compilation symbol. Verify DLL startup in your host
application when embedding.

Important ABI notes:

- Both `32bit\LUA.DLL` and `64bit\LUA.DLL` are **32-bit Windows DLLs** built by
  VB6. The `64bit` folder refers to `lua_Integer`, not the CPU architecture.
- The 32-bit DLL follows the 32-bit `lua_Integer` API.
- The 64-bit DLL runs the 64-bit-integer engine, but its exported
  `lua_pushinteger` and `lua_tointegerx` are still the 32-bit compatibility
  shims (VB6 `Long` return). It is not a drop-in C ABI for a standard
  `lua_Integer = __int64` C build.
- If you need the full 64-bit API from VB6, include the modules from
  `64bit\src\` directly in your VB6 project and call the `...64` functions.
  The DLL export list is in `LUA.DEF`.

For a DLL build, include the profile's `Common.bas`, `Dummy.cls`, `LUA.DEF`
and the `Win32API.tlb` reference as the supplied `.vbp` projects do.

### VB6 DLL demo

`demo\LuaDemo.vbp` hosts a Lua-driven Breakout mini game. The game logic,
layout, physics and WAV sample data live in `demo\breakout.lua`; VB6 supplies
the canvas primitives, keyboard polling, timing and `sndPlaySound` playback.
The demo also runs a startup pass over a broad part of the API (tables,
dump/load, coroutines, hooks, userdata and auxiliary functions). It calls
`lua_newstate` first because that entry point bootstraps the VB6 runtime
inside the DLL. See `demo\README.md`.

### Minimal single-module build

`32bit\Lua548VB6_32_min.vbp` and `64bit\Lua548VB6_64_min.vbp` contain the whole
runtime as one generated standard module plus a small `min_main.bas` entry
point. They are useful when a single-file drop-in is easier than the full
multi-module tree.
The minimal projects are normal EXEs; delete `min_main.bas` if you merge the
generated module into a project that already has a `Sub Main`.

`tools\MinProjectVB6\MinProject.exe` produces a different variant: it includes
every `.bas` module, including `mMain.bas`, so the result is a complete
CLI/self-test build rather than a compile-only stub. It also works on projects
outside this repository.

---

## How it works

### Module mapping

Each C translation unit has a VB6 module named `m` + the C base name:

```text
lapi.c      -> mApi.bas
lauxlib.c   -> mAuxlib.bas
lcode.c     -> mCode.bas
lvm.c       -> mVM.bas
ltable.c    -> mTable.bas
...
```

Support modules provide the pieces VB6 lacks:

| Module | Role |
|---|---|
| `mPlatform.bas` | Win32 heap, raw memory access, 32-bit unsigned helpers |
| `mCRT.bas` | `msvcrt` bindings, printf wrappers, IEEE-754 float semantics |
| `mLayout.bas` | Struct/field offsets for the raw memory layout |
| `mCallbacks.bas` | `AddressOf` / `DispCallFunc` callbacks and VARIANT-like arguments |
| `mConf.bas` | Limits, formats and numeric configuration |
| `mTValue.bas` | TValue/Node accessors and type predicates |
| `mApi2.bas` | Optional `...VB` wrappers accepting VB6 strings |
| `mInt64.bas` | 64-bit integer helpers used by the 64-bit profile |

### Raw memory

Lua objects live in Win32 heap blocks addressed by `Long`. Field access goes
through offsets in `mLayout.bas` and `MemGet*` / `MemPut*` / `CopyMemory`.
No VB6 `String` is stored inside Lua data structures; Lua strings, tables,
closures, prototypes and stacks use the same layout as the C implementation.

### Errors and calls

- `setjmp`/`longjmp` is emulated with VB6 `On Error` and `Err.Raise`.
  `luaD_throw` stores the Lua status and raises a private VB error;
  `luaD_rawrunprotected` catches it.
- C function pointers use `AddressOf` plus `DispCallFunc`. Pass
  `FnPtr(AddressOf Proc)` whenever a VB procedure is used as a C callback.
- Variadic C functions are exposed through explicit arity wrappers
  (`luaO_pushfstring1/2/3`, `luaL_error1/2/3`).

### Floating point

VB6 arithmetic raises errors where C produces `inf`/`nan`, and differs on
signed zero and `inf * 0`. The port routes float operations through `mCRT`
(`l_add`, `l_sub`, `l_mul`, `l_div`, `l_unm`) and comparisons through
`l_lt`, `l_le`, `l_eq` to reproduce IEEE-754 behavior.

### C runtime dependencies

The core does not depend on the CRT: memory comes from the Win32 heap;
string/memory scanning, `strtod`/`strtoul` and the IEEE-754 math helpers
(`l_pow`, `l_fmod`, `l_frexp`, `l_ldexp`, ...) are implemented in VB6.

`mCRT.bas` loads two system DLLs at startup:

| DLL | Used for | Notes |
|---|---|---|
| `msvcrt.dll` | `sprintf`, stdio (`FILE*`, `popen`), `time`/`strftime`, `getenv`, `system`, `remove`/`rename`, `setlocale`, `strerror` | Windows system DLL |
| `ucrtbase.dll` | C99 `snprintf` only | optional; falls back to msvcrt `_snprintf` plus manual NUL termination |

On the Windows versions tested here, `msvbvm60.dll` imports only Win32 DLLs,
so a build with no explicit CRT imports is feasible. The remaining work is:

- a C-compatible `printf`/`snprintf` (the largest piece: `%g`, `%e`, `%f`,
  `%a`, flags, width and precision);
- a `FILE*` replacement over `CreateFile`/`ReadFile`/`WriteFile` and pipes;
- Win32 replacements for `time`/`localtime`/`gmtime`/`mktime`/`strftime`,
  `getenv`, `system`, `remove`/`rename`, `tmpnam`/`tmpfile` and `setlocale`.

The small wrappers (`getenv`, `remove`, `rename`, `tmpnam`, `system`, `time`,
`clock`) map directly to `Environ$` or Win32 APIs; the formatter and the
stdio layer are the substantial parts.

### 64-bit integers

The 64-bit profile implements signed 64-bit arithmetic with two 32-bit halves
inside `mInt64.bas`: add/subtract with carry, 32x32-to-64 multiplication,
binary long division, bitwise operations and logical shifts, exact
Double-to-int64 conversion, and int64-to-decimal conversion. Table hashing,
the VM, the parser, the code generator and the bytecode dumper use the 64-bit
paths.

The 32-bit public API remains available. Compatibility functions reject values
that do not fit in 32 bits instead of truncating them.

### 32-bit arithmetic and VM performance

The 32-bit release projects remove VB6's integer overflow, array bounds and
FP exception checks. `mPlatform.bas` selects the arithmetic path with
`#Const WRAP32`:

- `WRAP32 = 1` (release): `AddW32`, `SubW32`, `MulW32` and `NegW32` use VB6's
  own `+`, `-`, `*` and `0 - a`, which wrap like C `int32` once overflow
  checks are removed.
- `WRAP32 = 0` (IDE/p-code): the same functions call the Double-based
  `...Safe` implementations.

The self-test compares both paths over boundary and random inputs and reports
`w32: fast arithmetic enabled` when the release path is compiled in.

Hot VM paths pass TValue pointers directly instead of calling the identity
`s2v` wrapper, call `setobj` instead of the `setobj2s`/`setobjs2s` wrappers,
and copy a value plus tag in one 9-byte move. A wider copy is not safe: a
`Node` stores `key_tt` at offset 9 and its chain pointer at offset 12.

`luaV_execute` decodes instruction fields with constant shifts instead of the
generic `getarg`/`U32Shr`/`MASK1` chain. An optional opcode histogram is
compiled in with `#Const PERF_STATS = 1` in `mVM.bas`; it writes
`perf_ops.log` from the CLI.

See `docs\PERF_PLAN_32BIT.md` for the measurement method, completed phases and
the remaining optimization plan.

### Bytecode

The 32-bit profile's dumps match a 32-bit `luac` built from the same Lua
sources. The 64-bit profile writes an 8-byte integer header field and matches a
C build with `lua_Integer = __int64`. Reference dumps and results are checked
in under `samples\bytecode` and `samples\bytecode64`.

---

## Repository layout

```text
32bit\                32-bit lua_Integer profile
  src\                VB6 modules (one per C translation unit, plus support modules)
  Lua548VB6_32.vbp    main EXE project
  Lua548VB6_32_AsDll.vbp
  Lua548VB6_32_min.*  generated single-module project
  Common.bas          VB6 runtime bootstrap for the DLL build
  Dummy.cls           public class required by the VB6 DLL project
  LUA.DEF             DLL export list
  LUA.DLL             prebuilt DLL
  Win32API.tlb        type library used by the DLL project

64bit\                64-bit lua_Integer profile
  src\                the 64-bit tree (includes mInt64.bas)
  Lua548VB6_64.vbp    main EXE project
  Lua548VB6_64_AsDll.vbp
  Lua548VB6_64_min.*  generated single-module project
  Common.bas, Dummy.cls, LUA.DEF, LUA.DLL, Win32API.tlb

demo\                 Lua-driven Breakout game (LuaDemo.vbp)
benchmarks\           VB6 performance comparison against a Lua4VB6 reference DLL
tools\                build scripts and the reference compiler
  MinProjectVB6\      generic VB6 min-project generator
```

Generated build outputs and logs are ignored by Git.

---

## Verification

### Self-test

The built-in self-test covers the heap and CRT layers, struct layouts, tables
and strings, the parser and code generator, the VM, every standard library,
the collector (weak tables, ephemerons, finalizers), coroutines, hooks, and
API helpers.

```text
32-bit: 1407 passed / 0 failed
64-bit: 1494 passed / 0 failed
```

The 32-bit count includes the opcode-decoding and arithmetic-path
equivalence checks added for the performance work. A build with
`WRAP32 = 0` fails the `w32: fast arithmetic enabled` check by design.

### Bytecode parity

- 32-bit: `samples\bytecode` contains C and VB dumps of the same scripts; the
  bundled `tools\luac32.exe` is the 32-bit reference.
- 64-bit: `samples\bytecode64` contains dumps validated byte-for-byte against
  a reference C Lua build with 64-bit integers. `RESULTS.txt` records the
  expected results, and both engines cross-load each other's chunks.

### C-vs-VB comparison

`LuaGameEngine\Samples\13 - Fail Test` contains a comparison harness that runs
the same Lua scripts through the C `LUA.DLL` and through the VB6 port. The C
DLL comes from [Lua4VB6](https://github.com/ebartsoft/Lua4VB6). It is
optional, but useful when changing error handling, float behavior or library
code.

### Performance benchmark

`benchmarks\LuaPerf.vbp` is a VB6 benchmark tool that loads a Lua4VB6
reference DLL (`lua4vb6\LUA.DLL`), `benchmarks\LUA_VB32.DLL` and
`64bit\LUA.DLL` at runtime, resolves the same small Lua C-API subset in each,
and runs the same Lua scripts through all three.

The 32-bit DLL must be a fresh build: use `Build.ps1 -Profile 32dll`, then
copy `32bit\LUA.DLL` to `benchmarks\LUA_VB32.DLL`. The reference DLL and its
`vcruntime140.dll` dependency live in `lua4vb6\`.

Build it once:

```powershell
& "<path-to-vb6>\Vb6.exe" /make "benchmarks\LuaPerf.vbp"
```

Run all three engines:

```powershell
benchmarks\LuaPerf.exe
```

| Flag | Effect |
|---|---|
| `--quick` | run only `int loop` and `float loop` |
| `--no-ref` | skip the Lua4VB6 reference |
| `--no32` | skip the 32-bit profile |
| `--no64` | skip the 64-bit profile |

Results are written to `benchmarks\perf_results.log`; the same report is
printed in the VB6 Immediate window when the project is run from the IDE.

Method: one warm-up pass and three measured runs per case, with a fresh Lua
state for every run. The reported time is the best of the three. State
creation and teardown are outside the timer. The cases cover integer and
float loops, array and hash tables, function calls, metatables, string
concatenation, `string.format`, `table.sort` and 64-bit integer arithmetic.

Representative run on a development machine (milliseconds, lower is better):

| Case | Lua4VB6 | VB6-32 | VB6-64 |
|---|---:|---:|---:|
| int loop | 11.747 | 471.403 | 1,898.446 |
| float loop | 20.337 | 650.654 | 1,536.508 |
| array | 17.682 | 496.511 | 1,645.627 |
| hash | 124.696 | 1,908.449 | 2,346.030 |
| functions | 41.335 | 1,879.162 | 3,832.345 |
| metatable | 32.403 | 1,138.348 | 1,860.413 |
| strings | 3.666 | 69.608 | 77.164 |
| format | 64.782 | 2,075.143 | 2,398.933 |
| sort | 39.369 | 1,200.186 | 3,637.757 |
| int64 math | 28.206 | n/a | 1,707.326 |
| **Total** | **384.223** | **9,889.463** | **20,940.550** |
| vs reference | 1.00x | 25.74x | 54.50x |

These values are illustrative. CPU, thermal state, build configuration and
GC behavior change the result; the reference total varies by 10-20% between
invocations. The 64-bit profile is slower because its `lua_Integer`
arithmetic uses two 32-bit halves and `mInt64.bas` helper calls. The 32-bit
profile is the optimized path described above; it improves by about 18% over
the first benchmarked build (12,055 ms -> 9,889 ms).

See `benchmarks\README.md` for DLL staging, flags and build details.

---

## Known limitations

- Both profiles are 32-bit Windows programs. The 64-bit profile provides
  64-bit integer semantics, not a 64-bit address space.
- The 64-bit DLL is not a drop-in replacement for a C build with a 64-bit
  `lua_Integer` ABI; its exported integer API is the VB6 `Long` compatibility
  layer. See "DLL usage" above.
- 32-bit and 64-bit bytecode are not interchangeable.
- `luaL_fileresult` / `luaL_execresult` approximate Win32 errors instead of
  using C `errno`/`strerror`.
- `luaL_traceback` is implemented but simplified relative to `lauxlib.c`.
- `inf`/`nan` text formatting follows the Microsoft C runtime style used by
  the profile. The 64-bit profile normalizes the exponent format to match a
  modern UCRT reference; the 32-bit profile keeps the legacy `msvcrt` form.
- The CLI and self-test live in `mMain.bas`; `mLuaApp.bas` and `mLuacApp.bas`
  are header-only translation stubs.
- VB6 must be installed to build. Modern Visual Studio alone is not enough.
- The 32-bit release arithmetic path relies on removed overflow checks. In the
  VB6 IDE (p-code) set `#Const WRAP32 = 0`; the fast path cannot be used there.
- The 32-bit benchmark total is still roughly 26x the C reference. The port is
  optimized for correctness and readable VB6 source, not C-level speed.
- The port's `lua_version` export returns `lua_Number` by value; the C API
  returns `const lua_Number *`. C hosts expecting the pointer are not
  source-compatible.

---

## Related projects

- [Lua4VB6](https://github.com/ebartsoft/Lua4VB6) -- the C build of `LUA.DLL`
  used as the reference in `benchmarks\` and in the C-vs-VB comparison sample.

---

## License

MIT. The Lua 5.4.8 upstream is distributed under the MIT license; the VB6
translation keeps the same license. See the copyright headers in the source
files for the full text.

---

## Credits

LuaVB6
by EBArtSoft@  
Created with Microsoft Visual Basic 6  
AI assistance: OpenCode + DeepSeek V4.1 Flash 1017
<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus software remove them and compile the project you need from Visual Studio. Never trust a .EXE from unknown source.
<br/>

> [!CAUTION]
> This project has not been sufficiently tested over a long enough period, nor with a large enough volume of scripts, to provide the level of security required for use in a production environment. Please back up your files before using it.
<br/>

> [!NOTE]
> Given its catastrophic performance compared to the C-based library, this project does not aim to replace it. Its primary purpose is educational; it also serves to provide small VB projects with a proven, easy-to-integrate scripting engine.
<br/>
