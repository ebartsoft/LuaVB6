# Lua performance benchmark

A VB6 benchmark that compares a Lua4VB6 reference DLL with the Lua548VB6
32-bit and 64-bit profiles.

The benchmark drives every engine through the same small C-API surface and
runs the same Lua scripts. It is intended to show relative cost, not to
produce a universal score.

---

## Files

```text
benchmarks\
  LuaPerf.vbp       VB6 project
  PerfMain.bas      host, benchmark cases, timing and report
  README.md         this file
```

`PerfMain.bas` also contains the small runtime DLL loader. The project uses
`mPlatform.bas` and `mCallbacks.bas` from `32bit\src\` for C strings and
`DispCallFunc`.

Generated output:

```text
benchmarks\perf_results.log
```

---

## Requirements

- Windows.
- Visual Basic 6.0 (`Vb6.exe`) to build the benchmark.
- The reference Lua DLL from
  [Lua4VB6](https://github.com/ebartsoft/Lua4VB6), normally placed at:

```text
lua4vb6\LUA.DLL
```

  If it is not there, the benchmark also looks for:

```text
LuaGameEngine\Samples\13 - Fail Test\LUA.DLL
..\..\windows.tool.Lua4VB6\LUA.DLL
```

  Keep the reference DLL's runtime dependencies next to it. For example, an
  MSVC-built `LUA.DLL` may need `vcruntime140.dll`; the comparison sample
  folder already contains both.

- The Lua548VB6 profile DLLs:
  - `benchmarks\LUA_VB32.DLL` if present, otherwise `32bit\LUA.DLL`
  - `benchmarks\LUA_VB64.DLL` if present, otherwise `64bit\LUA.DLL`

  The checked-in profile DLLs are used by default. If you rebuild one, copy
  the new DLL into `benchmarks\` under the name above, or pass its path on
  the command line.

---

## Build

From the repository root:

```powershell
& "<path-to-vb6>\Vb6.exe" /make "benchmarks\LuaPerf.vbp"
```

Or open `benchmarks\LuaPerf.vbp` in the VB6 IDE and press F5.

Optional: rebuild the profile DLLs from current source. `Build.ps1` writes
the DLL into the profile folder, so back up the tracked file first if you
want to keep it:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Build.ps1 -Profile 32dll -Vb6 "<path-to-vb6>\Vb6.exe"
copy /Y "32bit\LUA.DLL" "benchmarks\LUA_VB32.DLL"
```

The same pattern applies to `-Profile 64dll`, `64bit\LUA.DLL` and
`benchmarks\LUA_VB64.DLL`. Use a DLL that loads successfully: the benchmark
prints whether it detected 32-bit or 64-bit integers during its probe.

A rebuilt DLL must be validated before relying on its numbers. The AsDll
projects depend on the VB6 project's link/export settings; if a rebuilt DLL
fails the probe or crashes, use the checked-in DLL or a known-good build.

---

## Run

```powershell
benchmarks\LuaPerf.exe
```

Optional arguments:

```text
LuaPerf.exe [reference.dll] [vb32.dll] [vb64.dll]
```

Flags:

| Flag | Effect |
|---|---|
| `--quick` | run only the first two cases (`int loop`, `float loop`) |
| `--no-ref` | skip the reference engine |
| `--no32` | skip the Lua548VB6 32-bit engine |
| `--no64` | skip the Lua548VB6 64-bit engine |

Examples:

```powershell
benchmarks\LuaPerf.exe --quick
benchmarks\LuaPerf.exe --no64
benchmarks\LuaPerf.exe "lua4vb6\LUA.DLL" "benchmarks\LUA_VB32.DLL"
```

Results are written to `benchmarks\perf_results.log` and to the VB6
Immediate window when running from the IDE.

---

## Method

Each case runs the same Lua source on each engine through:

```text
luaL_newstate, luaL_openlibs, luaL_loadstring, lua_pcallk,
lua_tolstring, lua_settop, lua_close
```

Method details:

- A warm-up pass is followed by three measured runs; the best time is shown.
- Every measured run uses a fresh Lua state. The timer covers script loading
  and execution, not `luaL_newstate` or `lua_close`.
- The VB6 profile DLLs use a single-state-friendly lifecycle; states are left
  for process exit rather than closed and recreated repeatedly.
- The same script loop counts are used for every engine.
- The table reports milliseconds and the ratio against the reference DLL
  (`1.00x` means equal; lower is faster).

Cases cover integer loops, floating-point loops, array and hash tables,
function calls, metatables, string concatenation, `string.format`,
`table.sort`, and 64-bit integer arithmetic (skipped on 32-bit engines).

---

## Example result

One development-machine run produced:

| Engine | Total | vs reference |
|---|---:|---:|
| Lua4VB6 reference DLL | 384.223 ms | 1.00x |
| Lua548VB6 32-bit | 9,889.463 ms | 25.74x |
| Lua548VB6 64-bit | 20,940.550 ms | 54.50x |

These numbers are illustrative only. C versus VB6, debug versus release DLL
builds, CPU, Windows version and GC behavior all change the result; the
reference total varies by 10-20% between invocations.

The 32-bit profile was optimized after the first benchmarked build
(constant-folded instruction decoding, native wrapping arithmetic and
single-copy TValue moves), which reduced its total from about 12,055 ms to
about 9,889 ms. The 64-bit profile is still slower because its `lua_Integer`
arithmetic uses two 32-bit halves and helper calls inside VB6.

---

## Notes

- The benchmark loads DLLs with `LOAD_WITH_ALTERED_SEARCH_PATH`, so a
  reference DLL's own directory is searched for its dependency DLLs.
- The reference DLL must export `lua_pcallk` (Lua 5.4). Older Lua versions
  will fail the probe and be reported as unavailable.
- Engine labels are fixed; the actual DLL paths are printed in the log.
- QueryPerformanceCounter's low 32 bits are read as unsigned. Earlier builds
  could report a rare negative case time when a sample pair straddled the
  2^31 boundary.
- The benchmark does not modify Lua sources and does not require the C
  compiler or the upstream C source tree.
