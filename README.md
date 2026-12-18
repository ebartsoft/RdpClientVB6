# RdpClientVB6

A full-featured Remote Desktop Protocol (RDP) client written entirely in **Visual Basic 6**.

No ActiveX controls. No OCX components. No `mstsc`, no `mstscax`, and no external RDP library. Every protocol layer — from X.224 and TLS/CredSSP through MCS, bitmap decoding, clipboard redirection, audio playback, shared folders, and auto-reconnect — is implemented in VB6 and talks to Windows through native Win32 APIs.
<br/>

![Screenshot](screenshot.png)

## Features

### Protocol and security

- TCP transport with TPKT and X.224 connection negotiation
- MCS (T.125) connect/join, GCC conference creation, static virtual channels and dynamic virtual channels
- TLS via Windows SChannel (default) with an optional in-project TLS 1.2 stack
- Standard RDP Security (legacy RC4)
- CredSSP / Network Level Authentication (NLA) with NTLMv2, public-key binding and MIC
- Per-host certificate pinning with explicit trust confirmation (and optional verification disable for lab use)
- RDP capability negotiation, Confirm Active, finalization and fast-path/slow-path dispatch
- RDP 6.0 planar bitmap decoding
- RDP 6.1 bulk decompression (`MPPC` / raw literals) for fast-path and slow-path updates
- Server auto-detect handling (network characteristics and bandwidth measurement) over the MCS message channel

### Display and input

- 8-, 16-, 24- and 32-bpp bitmap updates, including RLE and raw bitmaps
- Fast-path bitmap and pointer updates
- Pointer cache, pointer color and pointer compositing
- Incremental dirty-rectangle painting for responsive updates
- Aspect-preserving scaling into the client window
- Full-screen mode with `F11` / `Ctrl+Alt+Break`
- Dynamic remote desktop resize via the DisplayControl dynamic virtual channel
- Remote desktop geometry and colour-depth negotiation
- Keyboard scancode input, extended keys and Windows-key forwarding
- Mouse movement, buttons, double-click and high-resolution wheel handling
- Ctrl+Alt+Del / Secure Attention Sequence and lock-screen unlock helpers

### Clipboard

- Bidirectional clipboard text: Unicode and ANSI
- Bidirectional images: `CF_DIB` and `CF_DIBV5`, with V5-to-V3 conversion and header normalization
- Bidirectional files and folder trees with streaming transfer
- Unicode filenames and path validation/sandboxing
- Clipboard format-list acknowledgement, retry and duplicate-announce suppression
- Outbound folder expansion into complete relative tree descriptors
- Lazy inbound file streaming on local paste via OLE virtual files (`FileGroupDescriptorW`/`FileContents`), using Explorer's native copy progress and cancel dialog
- Configurable transfer guardrails (512 MB default pull cap, 2 GB per-file limit)

### Shared folders and device redirection

- One shared local folder exposed as a redirected drive in the remote session
- Create, open, read, write, seek, close, rename, delete, mkdir, truncate and directory enumeration
- Query information, volume information and directory queries
- Large-file streaming with buffered channel framing and sequential-position caching
- Path sandboxing inside the shared folder
- Automatic re-announcement and continued use after session reconnection
- Advanced dialog folder picker and `.rdp` / `RdpClientVB6.ini` persistence

### Audio

- Remote audio output over the `rdpsnd` static channel
- PCM playback through Windows `waveOut`
- Remote volume control (`SNDC_SETVOLUME`)
- Audio device lifecycle management

### Session resilience and UI

- Server auto-reconnect using the reconnect cookie and derived security verifier
- Liveness refresh probes with retry and stalled-link detection
- Bounded reconnect attempts with exponential backoff
- Reconnect overlay with attempt count and cancel support
- Re-arming of clipboard, dynamic channels, RDPDR drive and audio after reconnect
- Connect and Advanced dialogs for host, port, credentials, size/depth, NLA, certificate verification, auto-reconnect, clipboard, shared folder, audio, speed, compression and experience options
- `.rdp` import/export subset (connection, display, credentials mode, NLA, auto-reconnect, clipboard, shared folder, audio, performance flags, compression, autodetect, alternate shell, shell directory, window position)
- INI persistence with password protection via Windows DPAPI and per-host certificate pin storage
- Stable idle, connecting, reconnecting and session-ended overlays
- Built-in BMP screenshot capture

### Diagnostics and testing

- Headless self-test suite (`/selftest`) covering byte layouts, protocol builders, crypto, bitmap decoding, clipboard, reconnect logic, shared-folder paths and more
- Micro-benchmarks (`/bench`) for bitmap, bulk decompression and RDPDR paths
- Debug probes and protocol inspection CLI in the debug build
- Release and debug builds with source normalization and ANSI-API hygiene checks in `build.ps1`

## How it works

RDP is a layered protocol. `RdpClientVB6` implements the layers in order, with no external protocol engine:

```mermaid
flowchart TD
    TCP["TCP :3389"]
    TPKT["TPKT / X.224 connection and negotiation"]
    SEC["Security: standard RDP / TLS / CredSSP-NLA"]
    MCS["MCS / GCC multiplexing and channels"]
    RDP["RDP security header, share control, capabilities"]
    DATA["Fast-path graphics & input + slow-path PDUs"]
    VC["Static channels: cliprdr, rdpsnd, rdpdr, drdynvc"]
    DVC["Dynamic channels: DisplayControl, ECHO, ..."]

    TCP --> TPKT --> SEC --> MCS --> RDP --> DATA
    MCS --> VC --> DVC
```

- **Connection and security** (`modSock`, `modTpkt`, `modTls`, `modSspi`, `modCredSsp`, `modRdpSec`): TCP connect, X.224 negotiation, SChannel TLS, optional in-project TLS 1.2, CredSSP/NLA and standard RDP key exchange.
- **Session and multiplexing** (`modMcs`, `modSession`, `modDvc`, `modDisp`): MCS/GCC connect and channel joins, capability exchange, finalization, PDU pump, dynamic channel management and display control.
- **Graphics and input** (`modBitmap`, `modPlanar`, `modBulk`, `modPointer`, `modWheel`, `frmClient`): bitmap decode, RLE/planar handling, RDP 6.1 bulk decompression, pointer compositing, incremental painting and input forwarding.
- **Virtual channels** (`modClipboard`, `modRdpsnd`, `modRdpdr`, `modDvc`): clipboard text/images/files, PCM audio, shared-folder redirection and ECHO dynamic-channel support.
- **Configuration and diagnostics** (`modIni`, `modRdpFile`, `modCert`, `modProbe`, `modTest`, `modMain`): INI and `.rdp` support, certificate pinning, probes, self-tests and benchmarks.
- **Native Windows boundary** (`modWin32`, `RdpWin32Api.idl`, `RdpWin32Api.tlb`): all Win32 declarations are centralized in `modWin32`; a generated type library is used for the normal build, with a `NO_TYPELIB` fallback that keeps declares behind wrappers.

The GUI is single-threaded and event-driven. A GUI timer pumps the non-blocking socket with a bounded time budget, keeping painting, input and channel state machines responsive without worker threads. All source files live in the project root.

## How to build

### Requirements

- Windows
- Visual Basic 6.0 compiler
- MIDL from the Windows SDK for regenerating the Win32 type library (`MIDL` environment variable or standard tool location)
- No third-party runtime dependencies: the produced executable uses only Windows DLLs

If the build scripts cannot find the VB6 compiler or `midl.exe`, point them at the installed tools in your environment.

### Build and self-test

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

The script regenerates `RdpWin32Api.tlb` from `RdpWin32Api.idl`, normalizes the VB6 sources, builds the debug and release executables, runs the headless self-tests, and fails unless the test log ends with `RESULT: PASS`.

Build and launch the release executable:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1 -Run
```

Or build without re-running the self-tests:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1 -SkipTests
```

### Run

```powershell
.\RdpClientVB6.exe
```

The client opens on the idle screen. Use **File > Connect...** to enter the target host and credentials. The debug build additionally exposes probe and diagnostic command-line modes (`/selftest`, `/bench`, `/session`, `/gui`, and individual protocol probes).

## Limitations

This project is a reference implementation and an engineering showcase rather than a hardened replacement for Microsoft's `mstsc`. Current limitations include:

| Area | Limitation |
|---|---|
| Security | Server trust uses Windows chain/hostname validation when available plus explicit per-host SHA-256 pinning for untrusted certificates. Revocation hardening and FIPS mode are not implemented. Standard RDP Security uses legacy RC4. |
| Licensing | No full license-acquisition state machine; the client relies on the server granting a session. |
| Graphics | Legacy bitmap path only. No GFX, RemoteFX, NSCodec, H.264, surface commands or drawing orders. |
| Graphics | No bitmap cache and no palette cache; 8-bpp sessions are rendered as grayscale; 16-bpp is assumed RGB565. |
| Transport | TCP only; no UDP transport and no RD Gateway support. |
| Devices | One shared folder only; no printer, smart-card, serial/parallel port or webcam redirection. |
| Audio | PCM playback only; no compressed audio codecs and no microphone/audio capture. |
| Display | Single monitor only; no multi-monitor layout. |
| `.rdp` support | Subset of the format; desktop scale factor, DPI and orientation keys are not imported/exported. |
| Clipboard and paths | 2 GB per-file inbound limit, 4,096 outbound entries, 259-character relative names, 512 MB default pull cap (configurable). `MAX_PATH` path limits; no `\\?\` long-path support. |
| Platform | 32-bit VB6 process; Windows only. Building requires the VB6 compiler and MIDL tooling. |

## Credits

- **Project creator and maintainer:** EBArtSoft@
- **AI development and testing assistance:** OpenCode and DeepSeek V4.1
- **Prior-art and protocol reference projects:** FreeRDP, rdesktop and xrdp
<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus software remove them and compile the project you need from Visual Studio. Never trust a .EXE from unknown source.
<br/>

> [!CAUTION]
> This project has not been sufficiently tested over a long enough period, to provide the level of security required for use in a production environment. Please back up your files before using it.
<br/>

> [!NOTE]
> This is a fan/educational project, not an official release, and is not affiliated with or endorsed by mstsc rights holders. Enjoy.

## License

MIT License. See [LICENSE](LICENSE).
