# 8-bit CPU and Main Memory Simulator

[Español](README.md) · **English**

An interactive, visual simulator of an 8-bit Von Neumann computer built in
**Excel + VBA**: a CPU with a simplified x86-like instruction set, system
buses with tri-state buffers and a control word, paged virtual memory, a
two-level cache, and input/output devices (a keyboard and an 8×1 LCD).

Capstone project for the **Final Exam of Computer Architecture (SIS-131)**,
Universidad Católica Boliviana "San Pablo", Santa Cruz Campus, semester
II-2026, taught by Ing. Paulo César Loayza Carrasco. The Final brings the
simulator of both partial exams together in one workbook, without the
technical debt they carried, and adds a CRUD program editor, register
indirect addressing through BX, the Clock replacement policy and the FAULT
lamp. Around the workbook are the bilingual portal on GitHub Pages, the
library of video capsules with Spanish and English subtitles, published in
batches, and a quantum computing module in Python with Qiskit.

**History.** The First Partial built the CPU, the assembler and a 256-byte
RAM. The Second Partial added the buses with tri-state buffers, the control
word, paged virtual memory, the caches and I/O, and was delivered as v2.2.0.
Release v2.3.0 closed its pending items before the Final.

| | |
|---|---|
| **Portal** | [duranzzz.github.io/von-neumann-cpu-8bits-final](https://duranzzz.github.io/von-neumann-cpu-8bits-final/), in Spanish and English |
| **Direct download** | [`SimuladorCPU8bits.xlsm`](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm), from the latest release (see [Download and open](#2-download-and-open)) |
| **User manual** | [`docs/MANUAL_EN.md`](docs/MANUAL_EN.md) |
| **Kanban board** | [Project 9 on GitHub Projects](https://github.com/users/Duranzzz/projects/9) |
| **Quantum module** | [`cuantica/`](cuantica/README_EN.md): the Bell state with Qiskit, with its [theory](docs/cuantica/TEORIA_EN.md) and [hardware](docs/cuantica/HARDWARE_EN.md) |
| **Defense slides** | [Open on the portal](https://duranzzz.github.io/von-neumann-cpu-8bits-final/docs/Defensa-Final.html?lang=en), in Spanish and English. [`docs/Defensa-Final.html`](docs/Defensa-Final.html) also opens offline from a copy of the repository |
| **License** | [MIT](LICENSE) for the code and documentation; the marks, logo and photos, in [`NOTICE.md`](NOTICE.md) |
| **Team** | «En mi compu sí le daba» |

The workbook's interface mixes English component names (from the class
slide) with Spanish messages, menus and sheet contents. The generated tables
below (control word, ISA, trace) come from the workbook's code, which writes
them in English for this document.

---

## Contents

1. [Team and responsibilities](#1-team-and-responsibilities)
2. [Download and open](#2-download-and-open)
3. [Usage](#3-usage)
4. [Architecture](#4-architecture)
5. [Instruction cycle and control word](#5-instruction-cycle-and-control-word)
6. [Virtual memory](#6-virtual-memory)
7. [Cache hierarchy](#7-cache-hierarchy)
8. [Input/output](#8-inputoutput)
9. [Instruction set (ISA)](#9-instruction-set-isa)
10. [Assembler](#10-assembler)
11. [Catalog programs and traces](#11-catalog-programs-and-traces)
12. [System console](#12-system-console)
13. [Build and test](#13-build-and-test)
14. [Project management](#14-project-management)
15. [Design decisions](#15-design-decisions)
16. [Team identity](#16-team-identity)
17. [Bibliography](#17-bibliography)

---

## 1. Team and responsibilities

<p align="center"><img src="assets/branding/team-logo.jpeg" alt="«En mi compu sí le daba» logo: an 8 × 8 cell chip with a green check mark" width="200"></p>

<p align="center"><a href="https://www.ucb.edu.bo/"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/branding/ucb-horizontal-oscuro.png"><img src="assets/branding/ucb-horizontal-claro.png" alt="Universidad Católica Boliviana San Pablo" width="239"></picture></a></p>

Official UCB identity: the 60th-anniversary variant on light backgrounds and the white logo on dark backgrounds. [Sources and usage](assets/branding/README.md).

**In the Second Partial:**

| Member | GitHub | Responsibilities (tasks assigned on the board) |
|---|---|---|
| Leonardo Durán | [@Duranzzz](https://github.com/Duranzzz) | Repository branches and rules, integration and workbook releases; design and re-encoding of the four-register ISA; CX and DX registers; memory access interface and 9-bit addresses; external bus, tri-state buffers, control word and bus rules; test suite, defense and final release |
| Luna Gallego | [@Luugallego17](https://github.com/Luugallego17) | Palette and identity; virtual address format and memory map; system map on the sheet; swap, frames, frame table, MMU, FIFO/LRU page faults and the virtual loader; RESET with write-back; program 3; matrix format buttons and polish; readability of the views; this README |
| Belén Mejía | [@belenmejia07](https://github.com/belenmejia07) | Design and implementation of the L1I, L1D and L2 caches and their panels; keyboard, LCD and the IN/OUT instructions; program catalog, programs 1 and 2 and the system console; Log and Teoria sheets; VBA name cleanup and test ordering; user manual and project document |

**In the Final Exam** (cards on [Project 9](https://github.com/users/Duranzzz/projects/9)):

| Member | Cards they own |
|---|---|
| Leonardo Durán | Verification of the travelling token, CLK and RESET on the control bus and the v2.3.0 baseline release; the catalog CRUD editor; register indirect addressing through BX; the Clock policy; the public repository and license; the quantum theory chapter; the capsules of pairs 2 and 6 and the GitHub Projects and Git practice; the final workbook release |
| Luna Gallego | Interactive frame table, code and data distinction in the matrix and the Second Partial acceptance checks; the workbook band for the Final; the manual screenshots; the Final READMEs and manuals; the portal; the capsule gallery; the capsules of pairs 1 and 4 and the Kanban and Gitflow theory; the quantum hardware chapter |
| Belén Mejía | Generated English tables, documentation consistency and CI with section selection; program 1 with `DEC CX` and `JNZ`; the FAULT lamp; the control-word equations; the team profiles and quantum page on the portal; the capsule format; the capsules of pairs 3, 5 and 8; the Qiskit Bell-state module; the defense slides |

The team consists of Leonardo, Luna, and Belén. Each task has an owner, and
each pull request is assigned to another team member for review
([Project management](#14-project-management)).

---

## 2. Download and open

1. Download **`SimuladorCPU8bits.xlsm`** from the
   [direct link](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm),
   which always points to the workbook of the latest release. Earlier ones,
   with their notes, are in [Releases](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases).
2. **Unblock it before opening it.** Right-click the file downloaded from
   the link above, open **Properties**, tick **Unblock** and click **OK**.

   ![Windows file properties with the Unblock checkbox selected](docs/img/instalacion-1-desbloquear.png)

   If Excel shows the red *Security Risk* banner, close the workbook
   and repeat the unblock step.

   ![Red Excel Security Risk banner explaining that macros are blocked](docs/img/instalacion-2-riesgo.png)
3. Open it with **Excel for Windows desktop**. If *Protected View*
   appears, click **Enable Editing**.

   ![Excel Protected View banner with the Enable Editing button](docs/img/instalacion-3-vista-protegida.png)

   Click **Enable Content** on the yellow bar. The map is visible
   with macros disabled and the buttons remain inactive. Excel for the
   web does not run VBA.

   ![Yellow Excel warning with the Enable Content button](docs/img/instalacion-4-habilitar-contenido.png)
4. The workbook always opens in its initial state: registers at zero, empty
   log and the chosen program already loaded. It does not ask to save on
   close; to keep a program of your own, give it a name in the catalog's
   **Save as** cell and press **Save** (it saves the workbook), or use
   **Ctrl+S**.

---

## 3. Usage

The **Simulador** sheet is a flat map of the system. The controls are at the
top left, with the **assembly editor** below them; the map is on the right:
the disk (catalog and swap), the MMU, the CPU, the trace, the external bus
and, at the bottom, the RAM, the caches and the I/O. The **Log** and
**Teoria** sheets are for reference. The [user manual](docs/MANUAL_EN.md)
explains every control in more detail.

![The whole Simulador sheet with example 1 halfway through: the team band, the controls with the editor, the disk, the MMU, the CPU and the trace at the top; the external bus in the middle; RAM, caches and input/output at the bottom](docs/img/vista-todo.png)

### Program and execution

1. Choose a program in the disk **catalog** (click its row or use the
   **Program** drop-down) and press **Load**, or type your own in the
   editor's *Código* column and press **LOAD**. **Assemble & Run**, in the
   catalog, assembles the editor, loads it and starts RUN in one click.
2. The program is assembled and written to the **virtual pages** of the
   swap. The RAM starts empty: the first fetch causes a page fault that
   brings page 0 into a frame. If there is an error, the line is marked in
   red and the message appears under the editor.
3. Run it:

| Button | What it does |
|---|---|
| **STEP** | One micro-operation (one clock cycle). |
| **STEP INSTR** | Finishes the current instruction. |
| **RUN ▶** | Runs continuously until `HLT` (or PAUSE). |
| **PAUSE ‖** | Stops RUN when the current micro-operation ends. |
| **↺ RESET** | Registers and PC to zero; modified pages go back to the swap and frames 0–6 are cleared to `00h` (see [LOAD and RESET](#load-and-reset)). |
| **Power** | Next to the title: turns the simulator on or off (green *ON*, grey *OFF*). While it is off, the controls that change the CPU do nothing (see [LOAD and RESET](#load-and-reset)). |

4. **Speed and animation:** the slider goes from 1 (slow) to 10 (fastest).
   With **Animar datos** the data travels along the buses; without it, RUN
   only lights up paths and registers and is much faster.

![The controls (Power, LOAD, STEP, STEP INSTR, RUN, PAUSE, RESET, the speed, Animar datos and the view buttons), the editor with example 1 and, on the right, the program catalog](docs/img/crud-catalogo.png)

### What you see while it runs

- The **yellow editor line** is the instruction being executed; the **phase
  indicator** and the **Microprogram** list mark the current
  micro-operation, and the **Control word** panel shows its control word.
- The **FAULT** lamp, below the Control Unit's clock, lights red when a
  fault stops the CPU: an invalid opcode, I/O with no device, the PC past
  `FFh`, executed data, an access to frame 7 or a bus collision. It shows the
  cause and the address, outlines the cell in the matrix and adds a `FAULT`
  row to the log; RESET, LOAD and Power turn it off
  ([manual, section 13](docs/MANUAL_EN.md#13-error-messages)).
- Buses have the color of their type (**blue** addresses, **light blue**
  virtual address, **green** data, **purple** control). The active path
  lights up in **orange** and each external bus lane shows its value.
- Next to each component sits its **tri-state buffer**: the value when it
  drives the bus, `Ld` when it loads from it, and `Z` when it is
  disconnected.
- The **MMU** panel shows every translation; the **frame table** and the
  **swap** show which page is in which frame.
- The **Byte trace** panel, below the disk, follows the key read by `IN` up
  to the swap: register, `STORE`, RAM, dirty page and write-back (program 5,
  [section 11](#11-catalog-programs-and-traces)).
- The **L1I**, **L1D** and **L2** panels show `HIT` or `MISS`, their lines and
  the hit rate; below them, **Cache path** gives the real path of each access
  (program 6, [section 11](#11-catalog-programs-and-traces)).
- The **RAM matrix** (8 frames of 32 bytes) separates code from data:
  blue = opcode, light blue = operand, green = data; free bytes keep their
  frame's tint. Thick blue border = PC, yellow = last cell read, salmon =
  last cell written.
- The **log** (next to the CPU, and complete in the `Log` sheet) lists every
  micro-operation with the registers and the control word in hex, binary and
  vertical form.

![CPU view with example 1 at micro-operation D5: the Microprogram list, the Control Unit with the FAULT lamp off, the ALU, the registers, the internal bus and, on the right, the log and the narration](docs/img/vista-cpu.png)

![CPU view after the DATO fault of a program with no HLT: the red lamp with «Fetched data at 02h», the narration and the FAULT row on top of the log](docs/img/fault-lampara.png)

### Matrix, inspector and live editing

- Select a matrix cell to see it in the **inspector**: physical and virtual
  address, frame and offset, and the byte in hexadecimal, binary, decimal
  and as an instruction.
- The inspector labels **Hexadecimal**, **Binario**, **Decimal** and
  **Mnemónico** are buttons: they switch **the whole matrix** to that
  format. LOAD and RESET switch it back to hexadecimal.
- Type a byte into a cell (`3F`, `#63` in decimal, `00111111b` in binary,
  `0x3F`) to change data or an instruction without reassembling; the cache
  line of that address is invalidated.

![Memoria view: the RAM matrix in hexadecimal with example 1, code in blue, data in green and the PC border](docs/img/memoria-hex.png)

### Navigation and reading

- The **Todo**, **CPU**, **Memoria**, **Disco**, **E/S** and **Demo** buttons
  set the zoom and scroll to each area; **Todo** is an overview for orientation. The
  zoom is computed from the size of the Excel window.
- **Memoria** frames only the RAM matrix (the 16 × 16 byte one) and brings it
  as close as it fits, up to Excel's 400 %. On a 1360×768 monitor with Excel
  maximized and the ribbon shown it opened at 130 %: hexadecimal and decimal
  read at about 12 pt, and binary and mnemonic, in two lines per cell, at
  about 6 pt, small but readable. The overview views stay below 100 % (on that
  monitor, Todo 35 %, CPU 65 %, Disco 51 % and E/S 65 %, which reaches down
  to the on-screen keyboard); other screens give other zooms.
- **Demo** is the recommended view to follow each STEP. It splits the window
  into two panes: on the left, the Control Unit (clock, Sequencer and
  control word); on the right, the last 18 log lines. STEP, STEP INSTR and
  Vista CPU sit above them. On that monitor it opened at 121 %, with the log
  at about 10 pt and the hexadecimal word at about 8 pt. **Vista CPU**
  removes the split to show registers and buses. Details in the
  [manual](docs/MANUAL_EN.md#recommended-view-for-the-demonstration-demo).
- With **Seguir la acción** ticked, the map scrolls by itself to the path
  that lights up, without changing the zoom.
- To read the small text of a panel, zoom Excel in on that area; the sheet
  has no frozen panes.

![Demo view: on the left the Control Unit with the clock at T 23, the Decoder, the IR, the PC and the control word; on the right the log, with the latest micro-operation on top](docs/img/vista-demo.png)

### Catalog, keyboard, LCD and console

- **Catalog** (disk), a complete CRUD editor:
  - **New** empties the editor and the name.
  - **Open** copies the chosen program to the editor and puts its name in
    *Save as*.
  - **Save** stores the editor under that name, also over a workbook
    example.
  - **Delete** removes the chosen program.
  - **Restore examples** brings back the 11 original examples.
  - **Verify** assembles without loading, **Load** loads the chosen
    program and **Assemble & Run** loads the editor and runs it.

  Replacing and deleting ask first on the sheet itself, with **Confirm** and
  **Cancel** ([section 11](#catalog-crud-editor)).
- **Keyboard:** type into the *Type* cell and press Enter, or click the
  **on-screen keyboard** (below the LCD and the console: letters, digits,
  `,` `.` `-` and **Space**, with **Caps**, **Shift** and **Backspace**);
  each character enters the 8-byte queue (`E0h`–`E7h`) that `IN` reads.
- **8×1 LCD:** shows the `E8h`–`EFh` video buffer written by `OUT`.
- **System console** (next to the keyboard): Spanish commands with English
  aliases to load, run and inspect the state
  ([section 12](#12-system-console)).

![E/S view after program 2 with «HOLA CPU» in the queue: the keyboard, the LCD showing HOLA CPU, the console with some commands and the on-screen keyboard](docs/img/vista-es.png)

---

## 4. Architecture

The CPU has **a single core** and a pure Von Neumann architecture: code and
data share the memory and the buses. It runs **one program, one process and
one thread**: LOAD replaces the loaded program and RUN executes it in a
single loop, one micro-operation at a time.

```mermaid
flowchart TB
    subgraph CPU["CPU"]
        direction LR
        subgraph UC["Control Unit"]
            CLK["Clock"] --> SEC["Sequencer"]
            IR["IR"] --> DEC["Decoder"] --> SEC
            SEC --> CW["Control word"]
            PC["PC"]
        end
        subgraph UAL["Arithmetic Logic Unit"]
            TMP["TMP1 · TMP2"] --> ALU{{"ALU"}}
            ALU --> FLG["Flags ZF CF SF OF"]
            REG["AX · BX · CX · DX"]
        end
        BUSI(("Internal<br/>data bus"))
        MAR["MAR"]
        MDR["MDR"]
        PC <--> BUSI
        IR <--> BUSI
        REG <--> BUSI
        ALU --> BUSI
        BUSI --> TMP
        MDR <--> BUSI
        PC -- "address path" --> MAR
        IR -- "address path" --> MAR
        REG -- "BX with [BX]: address path" --> MAR
    end
    subgraph BUSX["External bus"]
        VA["Virtual address · 9 bits"]
        PA["Address · physical or port"]
        DAT["Data · read and write"]
        CTL["Control · MEM_R MEM_W IO_R IO_W CLK RST"]
    end
    MAR --> VA --> MMU["MMU<br/>frame table"]
    MMU --> PA
    CW --> CTL
    MDR <--> DAT
    PA --> CACHE["Caches L1I · L1D · L2"]
    CACHE <--> RAM[("RAM 256 B<br/>8 frames of 32 B")]
    DAT <--> CACHE
    MMU <-->|"page fault"| SWAP[("Disk: 512 B swap<br/>program catalog")]
    PA --> ES["I/O: keyboard E0h–E7h<br/>LCD E8h–EFh"]
    DAT <--> ES
    CONS["System console"] -. "TECLA" .-> ES
```

| Class slide | Simulator | Role |
|---|---|---|
| C.P. | **PC** | Address of the next instruction (8 bits). |
| R.I. | **IR** | Opcode + operand of the current instruction. |
| RDM | **MAR** | Address (virtual, 9 bits) of the cell being read or written. |
| RIM | **MDR** | Data read from memory or about to be written to it. |
| Acumulador | **AX** (Accumulator) | General-purpose register (8 bits). |
| — | **BX**, **CX** (Counter), **DX** (Data) | General-purpose registers; in x86, CX counts loops and DX carries I/O data. |
| REN1, REN2 | **TMP1, TMP2** | Temporary input registers of the ALU. |
| C.OP. | **ALU** + **Operation** | The circuit that operates; the Sequencer tells it what to do (`ADD`, `SUB`, `INC`, `DEC`, `AND`, `OR`, `XOR`, `NOT`). |
| — | **Op 1, Op 2** | Operand selectors: Op 1 picks TMP1 or the PC; Op 2, TMP2 or the constant 1. |
| R. Estado | **Flags** (Status Register) | `ZF`, `CF`, `SF` and `OF`, updated by the ALU. |
| Decodificador, Secuenciador | **Decoder, Sequencer** | Together, the Control Unit: they interpret the opcode and issue the control word. |

**Flags** (x86 semantics):

| Flag | Set when | Example |
|---|---|---|
| `ZF` zero | the result is 0 | `42 − 42 = 0` |
| `CF` carry | there is an unsigned carry or borrow | `200 + 60 = 260` → result `04h`, CF = 1 |
| `SF` sign | bit 7 of the result is 1 (negative in two's complement) | `5 − 7 = FEh` |
| `OF` overflow | the signed result leaves −128..127 | `100 + 30 = 130` → read as −126 |

`INC` and `DEC` leave `CF` unchanged; `AND`, `OR` and `XOR` set `CF = OF = 0`;
`NOT`, `MOV`, `LOAD`, `STORE`, `IN` and `OUT` change no flag.

### Internal and external buses

The **internal data bus** connects the ALU with AX, BX, CX, DX, PC, IR, MAR
and MDR inside the CPU; its paths light up in orange. The **external bus**
runs along the middle band of the map and connects the CPU with the MMU, the
caches, the RAM and the I/O:

| Bus | Lane | Direction | Tag |
|---|---|---|---|
| Virtual address | `BUSX_VA` | MAR → MMU (9 bits) | `VA 080h` |
| Address | `BUSX_DIR` | out of the MMU: physical address, or the port in `IN`/`OUT` | `PA 80h`, `Port 00h` |
| Data | `BUSX_DATR`, `BUSX_DATW` | reads towards the CPU, writes from it | `Read 07h`, `Write 0Fh` |
| Control | `BUSX_CTL` | `MEM_R`, `MEM_W`, `IO_R`, `IO_W`, `CLK` and `RST` | `MEM_R=1  MEM_W=0  IO_R=0  IO_W=0` |

Only `MEMREAD` (F2, D3 and the E2 of `LOAD`), `MEMWRITE` (the S1 of `STORE`),
`IN` and `OUT` open an external bus cycle; every other micro-operation leaves
it idle (dashed lane and grey tag).

**Control bus lines.** On the control lane, next to its tag, every line has
its own indicator: purple with `1` when it is active, grey with `0` at rest.

| Indicator | Line | Active |
|---|---|---|
| `RD` | `MEM_R` (Read) | During a memory read cycle: F2, D3 and the E2 of `LOAD`. |
| `WR` | `MEM_W` (Write) | During a memory write cycle: the S1 of `STORE`. |
| `IOR` · `IOW` | `IO_R` · `IO_W` (Enable I/O) | During `IN` and `OUT`: they enable the keyboard or the LCD instead of memory. |
| `CLK` | Clock | Changes level on every micro-operation (it is the parity of the T counter): one pulse per step; at rest, on HLT or powered off it stays still. |
| `RST` | Reset | While a RESET or a power on or off (*Power*) runs; it is released afterwards. |

At most one of `RD`, `WR`, `IOR` and `IOW` is active on each pulse (bus
rules). `CLK` and `RST` are not control-word bits: the clock and the reset
logic generate them, not the Sequencer.

### Tri-state buffers

Every component attached to a bus has an indicator next to its connection:
the value in orange when its buffer is enabled (*Enable* = 1: it drives the
bus), `Ld` in green when it loads what the bus carries (*Load* = 1), and `Z`
in grey when it is disconnected (high impedance).

On each pulse, at most one buffer drives each bus; the others stay in `Z`.
For example, in `E1 TMP1 ← AX` of `ADD AX, DX`, only AX puts its value on the
internal bus and only TMP1 loads it:

```mermaid
flowchart LR
    AX["AX"] --> bAX{{"En_AX = 1<br/>drives"}}
    DX["DX"] --> bDX{{"En_DX = 0<br/>Z"}}
    MDR["MDR"] --> bMDR{{"En_MDR = 0<br/>Z"}}
    ALU["ALU"] --> bALU{{"En_ALU = 0<br/>Z"}}
    bAX ==> BUS(("Internal<br/>data bus"))
    bDX -.- BUS
    bMDR -.- BUS
    bALU -.- BUS
    BUS ==>|"Ld_TMP1 = 1"| TMP1["TMP1"]
    BUS -.->|"Ld_TMP2 = 0"| TMP2["TMP2"]
```

| Bus | Drivers | Receivers |
|---|---|---|
| Internal data | PC, IR, AX, BX, CX, DX, ALU and MDR | PC, IR, AX, BX, CX, DX, MDR, TMP1 and TMP2 |
| Address path | PC, IR or, with `[BX]`, BX | MAR |
| Virtual address | MAR | MMU |
| Address | MMU (in `IN`/`OUT`, the MAR with the port) | cache and RAM |
| Data | on reads, whoever serves the access: `L1I`, `L1D`, `L2`, the RAM or the keyboard; on writes, the MDR | on reads, the MDR; on writes, the RAM, the cache if it holds the line, or the LCD |
| Control | Control Unit | — |

**Bus rules** (slide 17). After every control word the simulator checks that
each bus has **at most one driver** and that **at most one** of `MEM_R`,
`MEM_W`, `IO_R` and `IO_W` is active; several `Ld` at once are valid. If a
rule is broken, the CPU halts as it does on an invalid opcode and reports the
clashing signals (for example `bus INT: En_AX + En_BX`). No microprogram of
the ISA breaks them; the tests inject invalid pulses to check that the CPU
halts.

---

## 5. Instruction cycle and control word

```mermaid
stateDiagram-v2
    [*] --> FETCH: LOAD or RESET
    FETCH --> DECODE: F1 MAR ← PC · F2 MDR ← M[MAR] · F3 IR ← MDR · F4–F5 PC + 1 in the ALU
    DECODE --> EXECUTE: D1 decodes · D2–D6 operand if the instruction takes 2 bytes
    EXECUTE --> STORE: ALU, memory access, I/O or jump
    STORE --> FETCH: write-back to the register or to memory
    EXECUTE --> FETCH: jump or instruction without write-back
    FETCH --> HALT: HLT or FAULT (invalid opcode, PC past FFh, executed data, collision...)
    HALT --> [*]
```

Every instruction is split into micro-operations, **one per clock cycle**,
grouped into the four phases required by the assignment. The Control Unit
writes the **microprogram** of the current instruction and runs it row by
row.

| Phase | Micro-operations |
|---|---|
| **FETCH** | `F1 MAR ← PC` · `F2 MDR ← M[MAR]` · `F3 IR ← MDR` · the PC is incremented **in the ALU**: `F4 ALU INC` with Operand 1 = PC and Operand 2 = 1 (no flags) · `F5 PC ← ALU` |
| **DECODE** | `D1` the Decoder interprets the opcode and tells the Sequencer. If the instruction takes 2 bytes, it fetches the operand: `D2 MAR ← PC` · `D3 MDR ← M[MAR]` · `D4 IR.op ← MDR` · `D5`–`D6` PC + 1 in the ALU |
| **EXECUTE** | The ALU operates and updates the flags, memory is accessed (`MAR ← IR.op`, `MDR ← M[MAR]`), the I/O runs or the jump is evaluated. |
| **STORE** | Write-back: `reg ← ALU`, `reg ← MDR` or `M[MAR] ← MDR`. |

Example, `ADD AX, 05h` (2 bytes): F1–F5, D1–D6, `E1 TMP1 ← AX`,
`E2 TMP2 ← IR.op`, `E3 ALU ADD` (Op 1 = TMP1, Op 2 = TMP2), `S1 AX ← ALU`:
15 cycles.

As on the class slide ("the PC increments itself by 1 using the ALU"),
there is no separate incrementer: the Sequencer sets Operand 1 = PC,
Operand 2 = 1 and Operation = `INC`, and in the next cycle the result goes
back to the PC. That operation **does not load the flags**: if the increment
changed ZF, a `CMP` followed by `JZ` would lose its result.

### Control Unit

The Control Unit does not execute anything itself: on each pulse it decides
which paths open. The **Decoder** looks up the IR opcode in the ISA table
(the decoding ROM in `ModISA`) and tells the **Sequencer** the group, mode
and length of the instruction. The Sequencer builds the microprogram, issues
one row per pulse as the **control word** and, for conditional jumps, checks
the flags. Every control word is checked as it is issued: a bus with two
drivers, like an invalid opcode or an impossible access, stops the CPU and
lights the **FAULT lamp** with its cause.

```mermaid
flowchart LR
    CLK["Clock<br/>one pulse per micro-operation"] --> SEC
    IR["IR<br/>opcode"] --> DEC["Decoder<br/>ISA ROM"]
    DEC -->|"group, mode and length"| SEC["Sequencer<br/>microprogram of the instruction"]
    FLG["Flags<br/>ZF CF SF OF"] -->|"jump condition"| SEC
    SEC -->|"one row per pulse"| CW["Control word<br/>32 bits"]
    CW -->|"En_* and Ld_*"| BUF["Tri-state buffers<br/>of registers, ALU, MDR and I/O"]
    CW -->|"ALU_OP, SEL_A, SEL_B, Ld_FLG"| ALU["ALU"]
    CW -->|"MEM_R, MEM_W, IO_R, IO_W"| CTL["Control bus"]
    CW -.->|"bus rules"| CHK["Check<br/>one driver per bus"]
    CHK -.->|"collision"| FAULT["FAULT lamp"]
    DEC -.->|"invalid opcode"| FAULT
```

### Control word

On every clock pulse the Sequencer issues the **control word**
(*micro-palabra*): a **horizontal** vector of 32 signals, one per bit, that
enables the paths of that micro-operation. The *Control word* panel under
the Sequencer draws it (orange for `En`, green for `Ld`, purple for the
memory and I/O lines, blue for the ALU) and the Log sheet stores it on every
row: in hex (column T), in binary (U) and in vertical form (V).

| Micro-operation action | Active signals |
|---|---|
| `XFER src dst` | `En_src` + `Ld_dst`; the operand, the address (A8, IR.op) and the port leave through `En_IR` |
| `MEMREAD` | `MEM_R` + `Ld_MDR` |
| `MEMWRITE` | `MEM_W` + `En_MDR` |
| `IOREAD` (`IN`) | `IO_R` + `En_KBD` + `Ld_MDR` |
| `IOWRITE` (`OUT`) | `IO_W` + `En_MDR` + `Ld_LCD` |
| `ALU op` | `Ld_ALU`, `ALU_OP`, `SEL_A`, `SEL_B` and `Ld_FLG`. PC + 1: `SEL_A` = `SEL_B` = 1 and `INC`, no flags; `NOT`, no flags; `CMP` = `SUB` |
| `JMPIF` | `En_IR` + `Ld_PC` if the condition holds; none otherwise |
| `DECODE`, `CHK`, `HALT`, `NOTA` | None: the Sequencer resolves them itself |

**Specification**, from bit 31 to 0, generated in English from the
workbook's code (`ModControl`) by `build\Exportar-Doc.ps1`:

<!-- MICROPALABRA:INICIO -->
| Bit | Signal | Meaning | Active level |
|---:|---|---|---|
| 31 | `En_PC` | Drives its value: to the MAR through the address path, or onto the internal bus | 1 (high) |
| 30 | `Ld_PC` | Loads the data on the internal bus | 1 (high) |
| 29 | `Ld_MAR` | Loads the address (address path or internal bus) | 1 (high) |
| 28 | `MEM_R` | Memory read line of the control bus | 1 (high) |
| 27 | `MEM_W` | Memory write line | 1 (high) |
| 26 | `Ld_MDR` | Loads data: from the internal bus or from the data bus | 1 (high) |
| 25 | `En_MDR` | Drives its data: onto the internal bus or the data bus | 1 (high) |
| 24 | `Ld_IR` | Loads the opcode | 1 (high) |
| 23 | `Ld_IRop` | Loads the operand byte | 1 (high) |
| 22 | `En_IR` | Drives the operand, the address (A8, IR.op) or the port | 1 (high) |
| 21 | `Ld_TMP1` | Loads ALU Operand 1 | 1 (high) |
| 20 | `Ld_TMP2` | Loads ALU Operand 2 | 1 (high) |
| 19 | `SEL_A` | Operand 1 selector: 0 = TMP1, 1 = PC | 1 (high) |
| 18 | `SEL_B` | Operand 2 selector: 0 = TMP2, 1 = constant 1 | 1 (high) |
| 17 | `ALU_OP2` | ALU operation, bit 2 (see the table) | 1 (high) |
| 16 | `ALU_OP1` | ALU operation, bit 1 | 1 (high) |
| 15 | `ALU_OP0` | ALU operation, bit 0 | 1 (high) |
| 14 | `Ld_ALU` | The ALU computes and holds the result | 1 (high) |
| 13 | `Ld_FLG` | The status register loads the flags | 1 (high) |
| 12 | `En_ALU` | The ALU drives its result onto the internal bus | 1 (high) |
| 11 | `Ld_AX` | AX loads | 1 (high) |
| 10 | `En_AX` | AX drives its value | 1 (high) |
| 9 | `Ld_BX` | BX loads | 1 (high) |
| 8 | `En_BX` | BX drives its value | 1 (high) |
| 7 | `Ld_CX` | CX loads | 1 (high) |
| 6 | `En_CX` | CX drives its value | 1 (high) |
| 5 | `Ld_DX` | DX loads | 1 (high) |
| 4 | `En_DX` | DX drives its value | 1 (high) |
| 3 | `IO_R` | I/O read line | 1 (high) |
| 2 | `IO_W` | I/O write line | 1 (high) |
| 1 | `En_KBD` | The keyboard drives the head of its queue onto the data bus | 1 (high) |
| 0 | `Ld_LCD` | The LCD latch loads the data bus | 1 (high) |
<!-- MICROPALABRA:FIN -->

`ALU_OP` (bits 17–15): `000` ADD · `001` SUB · `010` INC · `011` DEC ·
`100` AND · `101` OR · `110` XOR · `111` NOT.

**Vertical word** (slide 17): the same pulses in 16 bits, with the fields
`EMISOR` (driver, 4), `DESTINO` (destination, 4), `ALU` (4) and
`MEM_R MEM_W IO_R IO_W`. Each micro-operation has at most one driver and one
destination, so their codes are enough; decoding it gives back exactly the
horizontal vector.

| Field | Codes |
|---|---|
| EMISOR | 0 none · 1 PC · 2 IR · 3 MDR · 4 ALU · 5 AX · 6 BX · 7 CX · 8 DX · 9 KBD |
| DESTINO | 0 none · 1 MAR · 2 MDR · 3 IR · 4 IR.op · 5 PC · 6 TMP1 · 7 TMP2 · 8 AX · 9 BX · 10 CX · 11 DX · 12 LCD |
| ALU | 0 none · 1 ADD · 2 SUB · 3 INC · 4 DEC · 5 AND · 6 OR · 7 XOR · 8 NOT · 9 PC + 1 |

| Micro | Operation | Horizontal | Vertical | Signals |
|---|---|---|---|---|
| F1 | `MAR ← PC` | `0xA0000000` | `0x1100` | `En_PC`, `Ld_MAR` |
| F2 | `MDR ← M[MAR]` | `0x14000000` | `0x0208` | `MEM_R`, `Ld_MDR` |
| F3 | `IR ← MDR` | `0x03000000` | `0x3300` | `En_MDR`, `Ld_IR` |
| F4 | `ALU INC` (PC + 1) | `0x000D4000` | `0x0090` | `SEL_A`, `SEL_B`, `ALU_OP1`, `Ld_ALU` |
| F5 | `PC ← ALU` | `0x40001000` | `0x4500` | `Ld_PC`, `En_ALU` |

### Activation equations

Each control-word bit is a **Boolean function** of the current micro-step and
of the lines the Decoder derives from the opcode: a sum of products, where
`+` is OR and `·` is AND. For example, `MEM_R` is 1 in `F2` and `D3` (the
fetches) and in `E2` of a `LOAD`. The equations come from the workbook's
microprograms (`ModControl.Doc_EcuacionesMarkdown`) through
`build\Exportar-Doc.ps1`, so they cannot drift from the code. Section 55 of
`Verificar.ps1` evaluates this same text in every micro-step of the 256
opcodes, with the jump condition at 0 and at 1, and checks that it gives
exactly the control word, `[BX]` included.

<!-- ECUACIONES:INICIO -->
| Bit | Signal | Activation equation |
|---:|---|---|
| 31 | `En_PC` | `F1 + D2` |
| 30 | `Ld_PC` | `F5 + D6 + E1·JMP + E2·JCC·COND` |
| 29 | `Ld_MAR` | `F1 + D2 + E1·(LOAD + STORE + IN + OUT)` |
| 28 | `MEM_R` | `F2 + D3 + E2·LOAD` |
| 27 | `MEM_W` | `S1·STORE` |
| 26 | `Ld_MDR` | `F2 + D3 + E2·(LOAD + STORE + IN + OUT)` |
| 25 | `En_MDR` | `F3 + D4 + S1·(LOAD + STORE + IN + OUT)` |
| 24 | `Ld_IR` | `F3` |
| 23 | `Ld_IRop` | `D4` |
| 22 | `En_IR` | `E1·(JMP + IN + OUT + MEM) + E2·(IMM + JCC·COND) + S1·MOV·IMM` |
| 21 | `Ld_TMP1` | `E1·(ALU + CMP + UNARY)` |
| 20 | `Ld_TMP2` | `E2·(ALU + CMP)` |
| 19 | `SEL_A` | `F4 + D5` |
| 18 | `SEL_B` | `F4 + D5 + E2·(INC + DEC)` |
| 17 | `ALU_OP2` | `E2·NOT + E3·(AND + OR + XOR)` |
| 16 | `ALU_OP1` | `F4 + D5 + E2·UNARY + E3·XOR` |
| 15 | `ALU_OP0` | `E2·(DEC + NOT) + E3·(CMP + SUB + OR)` |
| 14 | `Ld_ALU` | `F4 + D5 + E2·UNARY + E3` |
| 13 | `Ld_FLG` | `E2·(INC + DEC) + E3` |
| 12 | `En_ALU` | `F5 + D6 + S1·(ALU + UNARY)` |
| 11 | `Ld_AX` | `S1·dAX·(MOV + LOAD + ALU + UNARY + IN)` |
| 10 | `En_AX` | `E1·dAX·(ALU + CMP + UNARY) + E2·sAX + S1·MOV·sAX` |
| 9 | `Ld_BX` | `S1·dBX·(MOV + LOAD + ALU + UNARY + IN)` |
| 8 | `En_BX` | `E1·(BXI + dBX·(ALU + CMP + UNARY)) + E2·sBX + S1·MOV·sBX` |
| 7 | `Ld_CX` | `S1·dCX·(MOV + LOAD + ALU + UNARY + IN)` |
| 6 | `En_CX` | `E1·dCX·(ALU + CMP + UNARY) + E2·sCX + S1·MOV·sCX` |
| 5 | `Ld_DX` | `S1·dDX·(MOV + LOAD + ALU + UNARY + IN)` |
| 4 | `En_DX` | `E1·dDX·(ALU + CMP + UNARY) + E2·sDX + S1·MOV·sDX` |
| 3 | `IO_R` | `E2·IN` |
| 2 | `IO_W` | `S1·OUT` |
| 1 | `En_KBD` | `E2·IN` |
| 0 | `Ld_LCD` | `S1·OUT` |
| — | `En_MAR` | `MEM_R + MEM_W + IO_R + IO_W` |

| Term | Equals 1 when |
|---|---|
| `F1`–`F5`, `D1`–`D6`, `E1`–`E3`, `S1` | It is the micro-step being executed (the phase table above). `D2`–`D6` exist only for 2-byte instructions, and `E3` only for `ALU` and `CMP`. |
| `HLT`, `NOP`, `MOV`, `LOAD`, `STORE`, `CMP`, `JMP`, `IN`, `OUT` | The Decoder recognizes that instruction (`LOAD` and `STORE`, with `[dir]` or `[BX]`). |
| `ALU` | A two-operand operation that keeps its result: `ADD`, `SUB`, `AND`, `OR` or `XOR`. |
| `UNARY` | `INC`, `DEC` or `NOT`. |
| `JCC` | A conditional jump: `JZ`, `JNZ`, `JC`, `JNC`, `JS` or `JNS`. |
| `ADD`, `SUB`, `AND`, `OR`, `XOR`, `INC`, `DEC`, `NOT` | That ALU operation (`CMP` subtracts like `SUB`). |
| `IMM` · `MEM` · `BXI` | The second operand is immediate · an operand is a direct address `[dir]` · an operand is `[BX]`. |
| `dAX`–`dDX` · `sAX`–`sDX` | The destination (first operand) · the source (second operand) is that register. |
| `COND` | The condition tested by `CHK` in `E1` holds; it only matters in `E2` of `JCC`. |
| `·` · `+` | Logical AND · OR. |
| `En_MAR` | It takes no bit: it is the MAR buffer towards the external bus, active in every memory or I/O cycle. |
<!-- ECUACIONES:FIN -->

---

## 6. Virtual memory

The memory a program sees (**virtual**, 512 B) is separate from the real RAM
(**physical**, 256 B). The MMU translates every access with the frame table
and brings missing pages in from the swap.

| Address | Bits | Fields |
|---|:---:|---|
| Virtual (VA) | 9 | `VPN` (bits 8–5, page 0–15) · `offset` (bits 4–0, 0–31) |
| Physical (PA) | 8 | `PFN` (bits 7–5, frame 0–7) · `offset` (bits 4–0, 0–31) |

`VPN = VA \ 32` · `offset = VA mod 32` · `PA = PFN × 32 + offset`. The offset
is not translated: the MMU only replaces the page number with the frame
number.

**Virtual space** (16 pages × 32 B, stored in the disk's swap area):

| VA | Pages | Use |
|---|:---:|---|
| `000h`–`0FFh` | 0–7 | Code and data. The PC is 8 bits wide, so code and jump targets live here. |
| `100h`–`1FFh` | 8–15 | Data. Reached through the A8 bit that `LOAD` and `STORE` carry in their opcode. |

**Physical RAM** (8 frames × 32 B; the matrix shows two rows per frame):

| PA | Frame | Use |
|---|:---:|---|
| `00h`–`DFh` | 0–6 | Pageable: they hold virtual pages on demand. |
| `E0h`–`E7h` | 7 | Keyboard queue (8 B). |
| `E8h`–`EFh` | 7 | 8×1 LCD video buffer (8 B). |
| `F0h`–`FFh` | 7 | Reserved. |

**Frame 7 is pinned** to I/O: no page is ever assigned to it, it is never
replaced and it is not cached. Paging has 7 frames (224 B) for 16 pages
(512 B).

**Translation.** Every CPU access (`F2`, `D3`, the `E2` of `LOAD` and the
`S1` of `STORE`) goes through the MMU. The MMU panel shows VA, VPN, offset,
PFN and PA in hexadecimal and binary, the computation
`PA = PFN × 32 + offset` and the count of translations and faults.

**Frame table** (MMU area): per page, `P` (present), `PFN`, `D` (dirty: only
a write sets it), `R` (referenced), the load order (for FIFO) and the last
use in T cycles (for LRU). Clicking a row highlights the page in the swap
and, when it is present, its frame in RAM; it is only a query and does not
change the state.

Examples: `13Ah` → VPN 9, offset 26; `1FFh` → VPN 15, offset 31. With PFN 2
and offset 5, `PA = 45h`; with PFN 6 and offset 31, `PA = DFh`.

### Page faults

```mermaid
sequenceDiagram
    participant CPU
    participant MMU
    participant Table as Frame table
    participant Swap
    participant RAM
    participant Cache as Caches
    CPU->>MMU: access to VA (F2, D3, E2 of LOAD or S1 of STORE)
    MMU->>Table: looks up page VPN
    alt P = 1
        Table-->>MMU: PFN
    else P = 0: page fault
        MMU->>Table: lowest free frame (0–6) or FIFO / LRU / Clock victim
        opt the victim has D = 1
            RAM->>Swap: write-back of its 32 bytes
        end
        Swap->>RAM: the 32 bytes of the page enter the frame
        MMU->>Table: P = 1, PFN, load order
        MMU->>Cache: invalidates the 4 lines of the frame
    end
    MMU-->>CPU: PA = PFN × 32 + offset, the micro-operation resumes
```

An access to a page with `P = 0` pauses the micro-operation while the MMU
brings the page in; the access then resumes where it was and the
instruction finishes normally:

1. The MMU panel marks the fault in red and the narration explains it.
2. The page takes the **lowest-numbered free frame** (0–6). If none is free,
   the victim chosen by the panel's policy (*Policy*) leaves: **FIFO**, the
   one that entered first; **LRU**, the one used longest ago; or **Clock**,
   the first one the hand finds with `R = 0`.
3. If the victim has `D = 1`, its 32 bytes go back to the swap first
   (*write-back*); with `D = 0` it is simply dropped.
4. The 32 bytes of the page are copied from the swap into the frame.
5. The table marks the page (`P = 1`) and the caches invalidate the frame's
   lines.

**Clock (second chance).** A hand points to one of frames 0–6 and goes round
them in a circle; frame 7, the I/O frame, never joins the rotation.
- **With a free frame,** the page takes the lowest-numbered one and the hand
  does not move.
- **Without a free frame,** the hand looks at the page in its frame. If it
  has `R = 1`, it was used since the last pass: it gets a **second chance**,
  goes to `R = 0` and the hand moves on to the next frame. The first page
  with `R = 0` is the victim, and the hand stays on the next frame.
- **Every access sets R,** so a page still in use, like the code page, is
  back at `R = 1` before the hand reaches it.
- **LOAD, RESET and Power** put the hand back on frame 0. With *Clock*, the
  *Policy* panel says which frame it points to (`hand → frame 3`).

Example with program 4. When it writes to page 8, the seven frames are full
and all their pages have `R = 1`. The hand goes all the way round, leaving
`R = 0` in frames 0–6, and comes back to frame 0. Its page, code page 0,
already has `R = 0`: it is the victim. Page 8 enters frame 0 and the hand
moves to 1. Later, `LOAD BX, [040h]` finds code page 1 in frame 3 with
`R = 1`, because it was just used. That page is saved, and page 10 leaves
frame 4. The full table is in
[program 4](#program-4--swap-pressure-16-pages-112).

With *Animar datos* each step is shown separately. The *Policy* panel counts
evictions and write-backs; the MMU panel, translations and faults.

**Virtual loader.** LOAD writes each assembled byte to its virtual address
in the swap, together with its origin (editor row and kind: instruction
start, operand or data). The RAM is left at `00h` and every page has
`P = 0`, so the first fetch faults on page 0.

### The three policies on the same reference string

[Program 3](#program-3--page-faults-and-cache-misses-30) is the benchmark
for comparing the policies. Its code lives in page 0, and each of its two
rounds reads pages 1, 2, 3, 5, 6 and 8 and writes to page 4. Every
instruction fetch references page 0, and every `LOAD` or `STORE` also
references its data page. Without repeating consecutive references to the
same page, the **reference string** is (`*` marks a write, which sets
`D = 1`; `‖` separates the two rounds):

```text
0 1 0 1 0 2 0 3 0 4* 0 5 0 6 0 8 0 ‖ 1 0 1 0 2 0 3 0 4* 0 5 0 6 0 8 0
```

That is 57 accesses for 7 pageable frames (M0–M6). The first seven faults
fill the free frames and are the same under all three policies. From then
on, for every reference that faults under some policy:

| Access | Reference | FIFO | LRU | Clock |
|:---:|---|---|---|---|
| 1–23 | 0, 1, 2, 3, 4*, 5 and 6 | P0–P6 → M0–M6, no victim | same | same |
| 26 | 8 (`LOAD AX, [100h]`) | P8 → M0; P0 leaves, the first one in | P8 → M1; P1 leaves, because P0 was just used | The hand goes round setting `R = 0` in M0–M6; P8 → M0 and P0 leaves |
| 27 | 0 (fetch of `DEC`) | P0 → M1, P1 leaves | hit | P0 → M1, P1 leaves |
| 32 | 1 | P1 → M2, P2 leaves | P1 → M2, P2 leaves | P1 → M2, P2 leaves |
| 38 | 2 | P2 → M3, P3 leaves | P2 → M3, P3 leaves | P2 → M3, P3 leaves |
| 41 | 3 | P3 → M4; P4 leaves with `D = 1`: **write-back** | same as FIFO | same as FIFO |
| 44 | 4* | P4 → M5, P5 leaves | P4 → M5, P5 leaves | P4 → M5, P5 leaves |
| 47 | 5 | P5 → M6, P6 leaves | P5 → M6, P6 leaves | P5 → M6, P6 leaves |
| 50 | 6 | P6 → M0, P8 leaves | P6 → M1, P8 leaves | Another round with `R = 0`; P6 → M0 and P8 leaves |
| 53 | 8 | P8 → M1, P0 leaves | P8 → M2, P1 leaves | In M1, P0 has `R = 1`: second chance. P8 → M2 and P1 leaves |
| 54 | 0 (fetch of `DEC`) | P0 → M2, P1 leaves | hit | hit |
| **Total** | | **17 faults, 10 evictions, 1 write-back** | **15 faults, 8 evictions, 1 write-back** | **16 faults, 9 evictions, 1 write-back** |

FIFO evicts the code page twice, because it came in first, and brings it
back on the next fetch. LRU never evicts it, because every fetch uses it.
Clock starts like FIFO, because its first round clears every `R`, but at
access 53 it saves the code page, which was just used.

**On reaching `HLT`:**

| Frame | FIFO | LRU | Clock |
|:---:|---|---|---|
| M0 | P6 | P0 | P6 |
| M1 | P8 | P6 | P0 |
| M2 | P0 | P8 | P8 |
| M3 | P2 | P2 | P2, `R = 0` |
| M4 | P3 | P3 | P3, `R = 0` |
| M5 | P4, `D = 1` | P4, `D = 1` | P4, `D = 1` and `R = 0` |
| M6 | P5 | P5 | P5, `R = 0` |

With FIFO and LRU every resident page has `R = 1`, because only Clock clears
it; with Clock the hand ends at M3. Page 4 was written again in the second
round and stays in RAM with `D = 1`: a RESET would write it back to the swap
before emptying the frames. The caches and counters of this run are under
[program 3](#program-3--page-faults-and-cache-misses-30). Section 30 of
`Verificar.ps1` checks the FIFO and LRU counters, and section 53 the Clock
trace fault by fault.

### LOAD and RESET

| Action | CPU | Swap | Table and frames 0–6 | Caches and counters | Keyboard and LCD |
|---|---|---|---|---|---|
| **LOAD** | Registers and PC to 0 | Cleared, then receives the assembled program | Every page with P = 0, D = 0, R = 0; frames at `00h` | Invalid and at 0 | Empty |
| **RESET** | Registers and PC to 0 | Kept; first it receives the resident pages with D = 1 | Every page with P = 0, D = 0, R = 0; frames at `00h` | Invalid and at 0 | Empty |
| **Power: off** | Registers and PC to 0; a running RUN stops first, when the current micro-operation ends | Kept; first it receives the resident pages with D = 1 | Every page with P = 0, D = 0, R = 0; frames at `00h` | Invalid and at 0 | Empty; no keys accepted |
| **Power: on** | Registers and PC to 0 | Kept | Every page with P = 0, D = 0, R = 0; frames at `00h` | Invalid and at 0 | Empty |

After LOAD or RESET execution starts cold. RESET keeps in the swap the data
changed by the previous run, so it **does not guarantee the same fault and
hit counts**; to repeat a run exactly, use LOAD.

**Power.** The workbook opens powered on.

- **Turning it off** is an orderly shutdown. If RUN or STEP INSTR is
  running, the CPU stops when the current micro-operation ends and then
  powers off. The shutdown replaces a pending button, and no other button
  replaces it.
- **Turning it on** is a cold start, like RESET: the program is still in the
  swap, and STEP or RUN execute it from PC 0.
- **While it is off, these do nothing**: LOAD, STEP, STEP INSTR, RUN, RESET,
  the catalog **Load** buttons, **Assemble & Run**, the keyboard, editing
  the matrix and their console commands. They say that the simulator has to
  be turned on.
- **While it is off, these still work**: Power, the views, the editor, New,
  Open, Verify, Save, Delete, Restore examples, the formats and the query
  commands.
- The catalog and the swap are on the disk, so turning the simulator off
  does not change them.

---

## 7. Cache hierarchy

```mermaid
flowchart LR
    CPU["CPU<br/>MAR / MDR"] -- "VA" --> MMU["MMU"]
    MMU -- "PA" --> SEL{"PA ≥ E0h?<br/>frame 7"}
    SEL -- "no: fetch F2, D3" --> L1I["L1I<br/>1 line × 8 B"]
    SEL -- "no: data E2, S1" --> L1D["L1D<br/>1 line × 8 B"]
    L1I -- "miss" --> L2["Unified L2<br/>4 lines × 8 B, LRU"]
    L1D -- "miss" --> L2
    L2 -- "miss: 8 B" --> RAM[("RAM<br/>frames 0–6")]
    L1D -. "STORE: write-through" .-> RAM
    SEL -- "yes: I/O, not cached" --> ES[("Frame 7<br/>keyboard and LCD")]
```

| Cache | Lines | Bytes | Organization | Receives |
|---|:---:|:---:|---|---|
| L1I | 1 | 8 | one line | instruction fetches (F2, D3) |
| L1D | 1 | 8 | one line | data reads (E2 of `LOAD`) and writes (S1 of `STORE`) |
| L2 | 4 | 32 | fully associative, LRU replacement | L1I and L1D misses |

**Physical addresses.** The caches sit behind the MMU and use the 8-bit PA:
tag = `PA \ 8` (bits 7–3, 5 bits) and offset within the line = `PA mod 8`
(bits 2–0). Each line holds **V** (valid), the **tag** and its **8 bytes**;
L2 lines also keep their last use. A hit needs `V = 1` and a matching tag. A
32-byte frame is 4 lines.

**Policies:**

- **Fully associative L2 with LRU.** With 4 direct-mapped sets, code at
  `00h` and data at `80h` would fall into the same set and evict each other
  on every iteration. LRU is updated on every L2 access; L1 hits do not go
  through L2.
- **Writes: write-through without write-allocate.** Every `STORE` writes the
  RAM. If the line is in L1D, L1I or L2, that copy is updated; if not, it
  **is not loaded**. No line is ever dirty.
- **Inclusive:** every L1 line is also in L2; when L2 evicts a line, it
  invalidates it in L1I and L1D.
- **Invalidation:** a frame that receives another page invalidates its 4
  lines in the three caches; editing a byte in the matrix invalidates its
  line.
- **No caching for I/O:** an access with `PA ≥ E0h` goes straight to the RAM;
  a queue that changes by itself can never be stale in a cache.
- **LOAD and RESET:** all three caches are invalidated and the counters
  reset to 0.

**Reads** (fetch or `LOAD`): L1 hit → the data comes from L1. L1 miss and L2
hit → the line goes from L2 to L1. Miss in both → L2 victim (an invalid line
or the LRU one, which is also invalidated in L1), 8 B from the RAM into L2
and from L2 into L1.

**Panels.** L1I, L1D and L2 are shown as TAG | DATA tables (V, tag, line
address, 8 bytes and, in L2, the LRU order and last use). On every access
they show `HIT`, `MISS` or `-`, hits, misses, hit rate and a note on the last
access (`D 81h: L1D MISS, L2 HIT → L2`); under L2, the traffic with the RAM.

**Real paths (#114).** Under L2, the **Cache path** panel lists the four
latest events, newest first. They are the accesses with their path and the
invalidations, for example
`I 18h: L1I MISS → L2 MISS → RAM 18h–1Fh → L2 line 2 → L1I → MDR` or
`Frame 0 reused by a page fault: 4 line(s) invalidated in L1I, L2`. Below
them, the detail of the last access: the L2 victim and the L1 that loses it
through inclusion, the write-through, or the write with no write-allocate.
The narration of every read and write says which level served it. In a read
served by a cache the RAM is not read: the Selector-to-memory and
memory-to-MDR paths do not light up, and the byte leaves the cache through
its data guide. With *Animar datos*, each access is shown along the path it
took:

- a hit leaves L1;
- a miss brings the line from L2, or from the RAM to L2 and L1, and first
  shows in salmon the L2 victim and the L1 that loses it;
- a write enters the levels that hold the line;
- an invalidation marks the lines that leave.

The panel and the travel come after the address is on the bus. Without
animation the same is recorded with no pauses: caches, memory, counters and
bus rules end up the same.

**Hand trace** (cold start; `I` = fetch, `D` = data read, `W` = write; the
number after `@` is the step of last use in L2):

| # | Access | L1I | L1D | L2 | RAM | L2 state after | L1I / L1D after |
|---:|---|---|---|---|---|---|---|
| 1 | `I 00h` | miss | — | miss | reads line `00h` | `00h`@1 | `00h` / — |
| 2 | `D 80h` | — | miss | miss | reads line `80h` | `00h`@1, `80h`@2 | `00h` / `80h` |
| 3 | `W 81h` | — | hit: writes | hit: writes | writes `81h` | `00h`@1, `80h`@3 | `00h` / `80h` |
| 4 | `I 01h` | hit | — | — | — | same | `00h` / `80h` |
| 5 | `D 88h` | — | miss | miss | reads line `88h` | `00h`@1, `80h`@3, `88h`@5 | `00h` / `88h` |
| 6 | `W 90h` | — | miss | miss, not loaded | writes `90h` | same | `00h` / `88h` |
| 7 | `D 81h` | — | miss | hit: the value written in step 3 | — | `00h`@1, `80h`@7, `88h`@5 | `00h` / `80h` |
| 8 | `D 98h` | — | miss | miss | reads line `98h` | `00h`@1, `80h`@7, `88h`@5, `98h`@8 (full) | `00h` / `98h` |
| 9 | `D A0h` | — | miss | miss; LRU victim `00h`, also invalidated in L1I | reads line `A0h` | `A0h`@9, `80h`@7, `88h`@5, `98h`@8 | — / `A0h` |
| 10 | `I 02h` | miss (invalidated in step 9) | — | miss; LRU victim `88h` | reads line `00h` | `A0h`@9, `80h`@7, `00h`@10, `98h`@8 | `00h` / `A0h` |

| Trace totals | Hits | Misses |
|---|:---:|:---:|
| L1I (3 accesses) | 1 | 2 |
| L1D (7 accesses: 5 reads and 2 writes) | 1 | 6 |
| L2 (9 accesses) | 2 | 7 |
| RAM | 6 lines read (48 B) and 2 bytes written | |

The tests reproduce this trace exactly.

---

## 8. Input/output

The CPU reaches the I/O only through `IN` and `OUT`, never with `LOAD` or
`STORE`. During those cycles the address bus carries the **port number**
(`KBD` = `00h`, `LCD` = `01h`) and the control bus activates `IO_R` or
`IO_W` instead of `MEM_R` or `MEM_W`. The buffers live in frame 7, so they
are visible in the matrix.

| Instruction | `E1` | `E2` | `S1` |
|---|---|---|---|
| `IN reg, [KBD]` | `MAR ← port KBD (00h)` | `MDR ← KBD`: `IO_R` cycle; the keyboard drives the head of its queue onto the data bus (`En_KBD` = 1) | `reg ← MDR` |
| `OUT [LCD], reg` | `MAR ← port LCD (01h)` | `MDR ← reg` | `LCD ← MDR`: `IO_W` cycle; the LCD latch takes the data (`Ld_LCD` = 1) |

Both take 1 byte (the port is implied by the opcode) and change no flag.

**Keyboard.** A circular 8-byte queue at `E0h`–`E7h`: each character typed
into the panel enters as its ASCII code. The **head** (H) is the next byte
`IN` will read and the **tail** (T) is where the next key goes. Only
printable ASCII (`20h`–`7Eh`) is accepted; with the queue full (8 of 8) the
key is visibly rejected. With an empty queue, `IN` returns `00h`.

**On-screen keyboard.** Below the LCD and the console, 43 keys laid out like
a Latin American keyboard, without the keys that are not ASCII: `1`–`0` and
**Backspace**, `Q`–`P`, **Caps** and `A`–`L`, **Shift**, `Z`–`M` and `,` `.`
`-`, and a centred **Space**. Each click puts one byte into the queue, its key's
(`A` = `41h`, `a` = `61h`, `0` = `30h`, space = `20h`).

- **Caps** switches between upper case, as the workbook comes, and lower
  case.
- **Shift** applies to the next key and then releases itself: it gives
  `! " # $ % & / ( ) =` on `1`–`0`, `; : _` on `, . -` and the letter in the
  other case.
- **Backspace** deletes the last key still in the queue, the one `IN` has
  not read yet: the queue steps back and that byte returns to `00h`. With an
  empty queue it warns and deletes nothing.
- The labels show what each key will give, and Caps and Shift turn green
  while active. LOAD and RESET do not change them.

It goes through the same routine as the *Type* cell and the `TECLA` command
(`TecladoEncolar`), so with the queue full the key is rejected the same way.

**8×1 LCD.** Shows the `E8h`–`EFh` video buffer, like the data memory of an
HD44780. Each byte the latch takes goes to the cursor position, which
advances and wraps from `EFh` to `E8h`: ten characters `ABCDEFGHIJ` show as
`IJCDEFGH`. It is the only output of programs.

**Keyboard polling:**

```asm
espera: IN AX, [KBD]
        CMP AX, 0
        JZ espera       ; empty queue: read again
```

LOAD and RESET empty the queue and the video buffer (`00h`) and put the
cursor at `E8h`.

---

## 9. Instruction set (ISA)

Four general-purpose registers (`AX`, `BX`, `CX`, `DX`). The **high nibble of
the opcode is the operation** and the **low nibble, the mode**:

| High nibble | Operation | Low nibble | Bytes |
|:---:|---|---|:---:|
| `0` | `HLT` (`00h`), `NOP` (`01h`) | — | 1 |
| `1` `3` `4` `5` `7` `8` `9` | `MOV`, `ADD`, `SUB`, `CMP`, `AND`, `OR`, `XOR` | `0`–`3`: `reg, imm` (AX, BX, CX, DX) · `4`–`F`: `reg, reg` (pair table) | 2 · 1 |
| `2` | `LOAD` / `STORE` | bit 3: 0 = `LOAD`, 1 = `STORE` · bit 2: address bit A8 · bits 1–0: register | 2 |
| `6` | `INC`, `DEC`, `NOT` | `0`–`3` `INC` · `4`–`7` `DEC` · `8`–`B` `NOT` (AX, BX, CX, DX) | 1 |
| `A` | jumps | `0` `JMP` · `1` `JZ` · `2` `JNZ` · `3` `JC` · `4` `JNC` · `5` `JS` · `6` `JNS` | 2 |
| `B` | I/O | `0`–`3` `IN reg, [KBD]` · `4`–`7` `OUT [LCD], reg` | 1 |
| `C` | `LOAD` / `STORE` with `[BX]` | bit 3: 0 = `LOAD`, 1 = `STORE` · bit 2: A8 = 0 · bits 1–0: register | 1 |

Register codes: `AX` = 00, `BX` = 01, `CX` = 10, `DX` = 11.

**`reg, reg` pairs** (destination, source):

| Nibble | `4` | `5` | `6` | `7` | `8` | `9` | `A` | `B` | `C` | `D` | `E` | `F` |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Destination, source | AX, BX | AX, CX | AX, DX | BX, AX | BX, CX | BX, DX | CX, AX | CX, BX | CX, DX | DX, AX | DX, BX | DX, CX |

With `k = nibble − 4`, the destination is `k \ 3` and the source `k mod 3`,
plus 1 when that value is greater than or equal to the destination.

**9-bit addresses.** `LOAD` and `STORE` take 2 bytes: the operand carries the
low 8 bits of the address and the A8 bit travels in the opcode. With A8 = 0
(`20h`–`23h`, `28h`–`2Bh`) they reach `000h`–`0FFh`, and with A8 = 1
(`24h`–`27h`, `2Ch`–`2Fh`) `100h`–`1FFh`; in EXECUTE,
`E1 MAR ← (A8, IR.op)`. Jumps keep 8-bit targets.

**Register-indirect addressing through BX.** BX is the base register the
assignment asks for (§2.1): `LOAD reg, [BX]` reads the cell whose address is
the value of BX, and `STORE [BX], reg` writes to it.
- **Opcodes:** they take 1 byte, because the address does not travel in
  the instruction. They use the high nibble `C` with the same bits as group
  2. Bit 3: 0 = `LOAD` (`C0h`–`C3h`) and 1 = `STORE` (`C8h`–`CBh`). Bits
  1–0: the register.
- **The A8 bit.** In direct mode A8 comes from the opcode because the
  operand only carries 8 bits. Here the opcode sets it to 0 (bit 2 = 0), so
  the effective address is the 8-bit value of BX: `[BX]` reaches
  `000h`–`0FFh`, pages 0–7, where the programs' code and data live.
  `C4h`–`C7h` and `CCh`–`CFh`, the A8 = 1 ones, stay free. For
  `100h`–`1FFh`, direct `LOAD` and `STORE` are still used.
- **Only BX can be the base:** `[AX]`, `[CX]` and `[DX]` are assembler
  errors.

| Micro-operation | `LOAD reg, [BX]` | `STORE [BX], reg` |
|---|---|---|
| `E1` | `MAR ← BX`: `En_BX` + `Ld_MAR` along the address path (`BXA` indicator) | same |
| `E2` | `MDR ← M[MAR]`: `MEM_R` cycle | `MDR ← reg` |
| `S1` | `reg ← MDR` | `M[MAR] ← MDR`: `MEM_W` cycle |

On the map, the `BX → MAR` wire leaves the top edge of BX and enters the MAR
next to the PC input; in `E1` it lights up in orange. From `E2` on the
access is like any other: the MMU translates the address (with a page fault
if its page is not in RAM) and L1D serves it like a direct access to that
address.

| Example | Bytes |
|---|---|
| `LOAD AX, [080h]` | `20 80` |
| `LOAD CX, [1A0h]` | `26 A0` |
| `STORE [1FFh], DX` | `2F FF` |
| `MOV DX, CX` | `1F` |
| `ADD BX, 05h` | `31 05` |
| `IN AX, [KBD]` | `B0` |
| `OUT [LCD], AX` | `B4` |
| `LOAD DX, [BX]` | `C3` |
| `STORE [BX], AX` | `C8` |

**Opcodes.** 165 are defined and 91 are invalid (`02h`–`0Fh`, `6Ch`–`6Fh`,
`A7h`–`AFh`, `B8h`–`BFh`, `C4h`–`C7h` and `CCh`–`FFh`), which halt the CPU.
`HLT` is `00h`: if a program runs out of its code into an empty area, the
CPU halts.

Full table, generated in English from the workbook's code (`ModISA`) by
`build\Exportar-Doc.ps1` (*Operation* is the RTL operation, *Mode* the
addressing mode):

<!-- ISA:INICIO -->
| Opcode | Instruction | Bytes | Operation | Flags | Mode |
|:---:|---|:---:|---|:---:|---|
| `00h` | `HLT` | 1 | Stops the clock (end of program) | - | implicit |
| `01h` | `NOP` | 1 | No operation | - | implicit |
| `10h` | `MOV AX, imm8` | 2 | AX ← imm | - | immediate |
| `11h` | `MOV BX, imm8` | 2 | BX ← imm | - | immediate |
| `12h` | `MOV CX, imm8` | 2 | CX ← imm | - | immediate |
| `13h` | `MOV DX, imm8` | 2 | DX ← imm | - | immediate |
| `14h` | `MOV AX, BX` | 1 | AX ← BX | - | register |
| `15h` | `MOV AX, CX` | 1 | AX ← CX | - | register |
| `16h` | `MOV AX, DX` | 1 | AX ← DX | - | register |
| `17h` | `MOV BX, AX` | 1 | BX ← AX | - | register |
| `18h` | `MOV BX, CX` | 1 | BX ← CX | - | register |
| `19h` | `MOV BX, DX` | 1 | BX ← DX | - | register |
| `1Ah` | `MOV CX, AX` | 1 | CX ← AX | - | register |
| `1Bh` | `MOV CX, BX` | 1 | CX ← BX | - | register |
| `1Ch` | `MOV CX, DX` | 1 | CX ← DX | - | register |
| `1Dh` | `MOV DX, AX` | 1 | DX ← AX | - | register |
| `1Eh` | `MOV DX, BX` | 1 | DX ← BX | - | register |
| `1Fh` | `MOV DX, CX` | 1 | DX ← CX | - | register |
| `20h` | `LOAD AX, [0xxh]` | 2 | AX ← M[dir] | - | direct, A8 = 0 |
| `21h` | `LOAD BX, [0xxh]` | 2 | BX ← M[dir] | - | direct, A8 = 0 |
| `22h` | `LOAD CX, [0xxh]` | 2 | CX ← M[dir] | - | direct, A8 = 0 |
| `23h` | `LOAD DX, [0xxh]` | 2 | DX ← M[dir] | - | direct, A8 = 0 |
| `24h` | `LOAD AX, [1xxh]` | 2 | AX ← M[100h + dir] | - | direct, A8 = 1 |
| `25h` | `LOAD BX, [1xxh]` | 2 | BX ← M[100h + dir] | - | direct, A8 = 1 |
| `26h` | `LOAD CX, [1xxh]` | 2 | CX ← M[100h + dir] | - | direct, A8 = 1 |
| `27h` | `LOAD DX, [1xxh]` | 2 | DX ← M[100h + dir] | - | direct, A8 = 1 |
| `28h` | `STORE [0xxh], AX` | 2 | M[dir] ← AX | - | direct, A8 = 0 |
| `29h` | `STORE [0xxh], BX` | 2 | M[dir] ← BX | - | direct, A8 = 0 |
| `2Ah` | `STORE [0xxh], CX` | 2 | M[dir] ← CX | - | direct, A8 = 0 |
| `2Bh` | `STORE [0xxh], DX` | 2 | M[dir] ← DX | - | direct, A8 = 0 |
| `2Ch` | `STORE [1xxh], AX` | 2 | M[100h + dir] ← AX | - | direct, A8 = 1 |
| `2Dh` | `STORE [1xxh], BX` | 2 | M[100h + dir] ← BX | - | direct, A8 = 1 |
| `2Eh` | `STORE [1xxh], CX` | 2 | M[100h + dir] ← CX | - | direct, A8 = 1 |
| `2Fh` | `STORE [1xxh], DX` | 2 | M[100h + dir] ← DX | - | direct, A8 = 1 |
| `30h` | `ADD AX, imm8` | 2 | AX ← AX + imm | ZF CF SF OF | immediate |
| `31h` | `ADD BX, imm8` | 2 | BX ← BX + imm | ZF CF SF OF | immediate |
| `32h` | `ADD CX, imm8` | 2 | CX ← CX + imm | ZF CF SF OF | immediate |
| `33h` | `ADD DX, imm8` | 2 | DX ← DX + imm | ZF CF SF OF | immediate |
| `34h` | `ADD AX, BX` | 1 | AX ← AX + BX | ZF CF SF OF | register |
| `35h` | `ADD AX, CX` | 1 | AX ← AX + CX | ZF CF SF OF | register |
| `36h` | `ADD AX, DX` | 1 | AX ← AX + DX | ZF CF SF OF | register |
| `37h` | `ADD BX, AX` | 1 | BX ← BX + AX | ZF CF SF OF | register |
| `38h` | `ADD BX, CX` | 1 | BX ← BX + CX | ZF CF SF OF | register |
| `39h` | `ADD BX, DX` | 1 | BX ← BX + DX | ZF CF SF OF | register |
| `3Ah` | `ADD CX, AX` | 1 | CX ← CX + AX | ZF CF SF OF | register |
| `3Bh` | `ADD CX, BX` | 1 | CX ← CX + BX | ZF CF SF OF | register |
| `3Ch` | `ADD CX, DX` | 1 | CX ← CX + DX | ZF CF SF OF | register |
| `3Dh` | `ADD DX, AX` | 1 | DX ← DX + AX | ZF CF SF OF | register |
| `3Eh` | `ADD DX, BX` | 1 | DX ← DX + BX | ZF CF SF OF | register |
| `3Fh` | `ADD DX, CX` | 1 | DX ← DX + CX | ZF CF SF OF | register |
| `40h` | `SUB AX, imm8` | 2 | AX ← AX - imm | ZF CF SF OF | immediate |
| `41h` | `SUB BX, imm8` | 2 | BX ← BX - imm | ZF CF SF OF | immediate |
| `42h` | `SUB CX, imm8` | 2 | CX ← CX - imm | ZF CF SF OF | immediate |
| `43h` | `SUB DX, imm8` | 2 | DX ← DX - imm | ZF CF SF OF | immediate |
| `44h` | `SUB AX, BX` | 1 | AX ← AX - BX | ZF CF SF OF | register |
| `45h` | `SUB AX, CX` | 1 | AX ← AX - CX | ZF CF SF OF | register |
| `46h` | `SUB AX, DX` | 1 | AX ← AX - DX | ZF CF SF OF | register |
| `47h` | `SUB BX, AX` | 1 | BX ← BX - AX | ZF CF SF OF | register |
| `48h` | `SUB BX, CX` | 1 | BX ← BX - CX | ZF CF SF OF | register |
| `49h` | `SUB BX, DX` | 1 | BX ← BX - DX | ZF CF SF OF | register |
| `4Ah` | `SUB CX, AX` | 1 | CX ← CX - AX | ZF CF SF OF | register |
| `4Bh` | `SUB CX, BX` | 1 | CX ← CX - BX | ZF CF SF OF | register |
| `4Ch` | `SUB CX, DX` | 1 | CX ← CX - DX | ZF CF SF OF | register |
| `4Dh` | `SUB DX, AX` | 1 | DX ← DX - AX | ZF CF SF OF | register |
| `4Eh` | `SUB DX, BX` | 1 | DX ← DX - BX | ZF CF SF OF | register |
| `4Fh` | `SUB DX, CX` | 1 | DX ← DX - CX | ZF CF SF OF | register |
| `50h` | `CMP AX, imm8` | 2 | flags ← AX - imm | ZF CF SF OF | immediate |
| `51h` | `CMP BX, imm8` | 2 | flags ← BX - imm | ZF CF SF OF | immediate |
| `52h` | `CMP CX, imm8` | 2 | flags ← CX - imm | ZF CF SF OF | immediate |
| `53h` | `CMP DX, imm8` | 2 | flags ← DX - imm | ZF CF SF OF | immediate |
| `54h` | `CMP AX, BX` | 1 | flags ← AX - BX | ZF CF SF OF | register |
| `55h` | `CMP AX, CX` | 1 | flags ← AX - CX | ZF CF SF OF | register |
| `56h` | `CMP AX, DX` | 1 | flags ← AX - DX | ZF CF SF OF | register |
| `57h` | `CMP BX, AX` | 1 | flags ← BX - AX | ZF CF SF OF | register |
| `58h` | `CMP BX, CX` | 1 | flags ← BX - CX | ZF CF SF OF | register |
| `59h` | `CMP BX, DX` | 1 | flags ← BX - DX | ZF CF SF OF | register |
| `5Ah` | `CMP CX, AX` | 1 | flags ← CX - AX | ZF CF SF OF | register |
| `5Bh` | `CMP CX, BX` | 1 | flags ← CX - BX | ZF CF SF OF | register |
| `5Ch` | `CMP CX, DX` | 1 | flags ← CX - DX | ZF CF SF OF | register |
| `5Dh` | `CMP DX, AX` | 1 | flags ← DX - AX | ZF CF SF OF | register |
| `5Eh` | `CMP DX, BX` | 1 | flags ← DX - BX | ZF CF SF OF | register |
| `5Fh` | `CMP DX, CX` | 1 | flags ← DX - CX | ZF CF SF OF | register |
| `60h` | `INC AX` | 1 | AX ← AX + 1 | ZF SF OF | register |
| `61h` | `INC BX` | 1 | BX ← BX + 1 | ZF SF OF | register |
| `62h` | `INC CX` | 1 | CX ← CX + 1 | ZF SF OF | register |
| `63h` | `INC DX` | 1 | DX ← DX + 1 | ZF SF OF | register |
| `64h` | `DEC AX` | 1 | AX ← AX - 1 | ZF SF OF | register |
| `65h` | `DEC BX` | 1 | BX ← BX - 1 | ZF SF OF | register |
| `66h` | `DEC CX` | 1 | CX ← CX - 1 | ZF SF OF | register |
| `67h` | `DEC DX` | 1 | DX ← DX - 1 | ZF SF OF | register |
| `68h` | `NOT AX` | 1 | AX ← NOT AX | - | register |
| `69h` | `NOT BX` | 1 | BX ← NOT BX | - | register |
| `6Ah` | `NOT CX` | 1 | CX ← NOT CX | - | register |
| `6Bh` | `NOT DX` | 1 | DX ← NOT DX | - | register |
| `70h` | `AND AX, imm8` | 2 | AX ← AX AND imm | ZF CF SF OF | immediate |
| `71h` | `AND BX, imm8` | 2 | BX ← BX AND imm | ZF CF SF OF | immediate |
| `72h` | `AND CX, imm8` | 2 | CX ← CX AND imm | ZF CF SF OF | immediate |
| `73h` | `AND DX, imm8` | 2 | DX ← DX AND imm | ZF CF SF OF | immediate |
| `74h` | `AND AX, BX` | 1 | AX ← AX AND BX | ZF CF SF OF | register |
| `75h` | `AND AX, CX` | 1 | AX ← AX AND CX | ZF CF SF OF | register |
| `76h` | `AND AX, DX` | 1 | AX ← AX AND DX | ZF CF SF OF | register |
| `77h` | `AND BX, AX` | 1 | BX ← BX AND AX | ZF CF SF OF | register |
| `78h` | `AND BX, CX` | 1 | BX ← BX AND CX | ZF CF SF OF | register |
| `79h` | `AND BX, DX` | 1 | BX ← BX AND DX | ZF CF SF OF | register |
| `7Ah` | `AND CX, AX` | 1 | CX ← CX AND AX | ZF CF SF OF | register |
| `7Bh` | `AND CX, BX` | 1 | CX ← CX AND BX | ZF CF SF OF | register |
| `7Ch` | `AND CX, DX` | 1 | CX ← CX AND DX | ZF CF SF OF | register |
| `7Dh` | `AND DX, AX` | 1 | DX ← DX AND AX | ZF CF SF OF | register |
| `7Eh` | `AND DX, BX` | 1 | DX ← DX AND BX | ZF CF SF OF | register |
| `7Fh` | `AND DX, CX` | 1 | DX ← DX AND CX | ZF CF SF OF | register |
| `80h` | `OR AX, imm8` | 2 | AX ← AX OR imm | ZF CF SF OF | immediate |
| `81h` | `OR BX, imm8` | 2 | BX ← BX OR imm | ZF CF SF OF | immediate |
| `82h` | `OR CX, imm8` | 2 | CX ← CX OR imm | ZF CF SF OF | immediate |
| `83h` | `OR DX, imm8` | 2 | DX ← DX OR imm | ZF CF SF OF | immediate |
| `84h` | `OR AX, BX` | 1 | AX ← AX OR BX | ZF CF SF OF | register |
| `85h` | `OR AX, CX` | 1 | AX ← AX OR CX | ZF CF SF OF | register |
| `86h` | `OR AX, DX` | 1 | AX ← AX OR DX | ZF CF SF OF | register |
| `87h` | `OR BX, AX` | 1 | BX ← BX OR AX | ZF CF SF OF | register |
| `88h` | `OR BX, CX` | 1 | BX ← BX OR CX | ZF CF SF OF | register |
| `89h` | `OR BX, DX` | 1 | BX ← BX OR DX | ZF CF SF OF | register |
| `8Ah` | `OR CX, AX` | 1 | CX ← CX OR AX | ZF CF SF OF | register |
| `8Bh` | `OR CX, BX` | 1 | CX ← CX OR BX | ZF CF SF OF | register |
| `8Ch` | `OR CX, DX` | 1 | CX ← CX OR DX | ZF CF SF OF | register |
| `8Dh` | `OR DX, AX` | 1 | DX ← DX OR AX | ZF CF SF OF | register |
| `8Eh` | `OR DX, BX` | 1 | DX ← DX OR BX | ZF CF SF OF | register |
| `8Fh` | `OR DX, CX` | 1 | DX ← DX OR CX | ZF CF SF OF | register |
| `90h` | `XOR AX, imm8` | 2 | AX ← AX XOR imm | ZF CF SF OF | immediate |
| `91h` | `XOR BX, imm8` | 2 | BX ← BX XOR imm | ZF CF SF OF | immediate |
| `92h` | `XOR CX, imm8` | 2 | CX ← CX XOR imm | ZF CF SF OF | immediate |
| `93h` | `XOR DX, imm8` | 2 | DX ← DX XOR imm | ZF CF SF OF | immediate |
| `94h` | `XOR AX, BX` | 1 | AX ← AX XOR BX | ZF CF SF OF | register |
| `95h` | `XOR AX, CX` | 1 | AX ← AX XOR CX | ZF CF SF OF | register |
| `96h` | `XOR AX, DX` | 1 | AX ← AX XOR DX | ZF CF SF OF | register |
| `97h` | `XOR BX, AX` | 1 | BX ← BX XOR AX | ZF CF SF OF | register |
| `98h` | `XOR BX, CX` | 1 | BX ← BX XOR CX | ZF CF SF OF | register |
| `99h` | `XOR BX, DX` | 1 | BX ← BX XOR DX | ZF CF SF OF | register |
| `9Ah` | `XOR CX, AX` | 1 | CX ← CX XOR AX | ZF CF SF OF | register |
| `9Bh` | `XOR CX, BX` | 1 | CX ← CX XOR BX | ZF CF SF OF | register |
| `9Ch` | `XOR CX, DX` | 1 | CX ← CX XOR DX | ZF CF SF OF | register |
| `9Dh` | `XOR DX, AX` | 1 | DX ← DX XOR AX | ZF CF SF OF | register |
| `9Eh` | `XOR DX, BX` | 1 | DX ← DX XOR BX | ZF CF SF OF | register |
| `9Fh` | `XOR DX, CX` | 1 | DX ← DX XOR CX | ZF CF SF OF | register |
| `A0h` | `JMP dir` | 2 | PC ← dir | - | direct jump |
| `A1h` | `JZ dir` | 2 | if ZF=1: PC ← dir | - | direct jump |
| `A2h` | `JNZ dir` | 2 | if ZF=0: PC ← dir | - | direct jump |
| `A3h` | `JC dir` | 2 | if CF=1: PC ← dir | - | direct jump |
| `A4h` | `JNC dir` | 2 | if CF=0: PC ← dir | - | direct jump |
| `A5h` | `JS dir` | 2 | if SF=1: PC ← dir | - | direct jump |
| `A6h` | `JNS dir` | 2 | if SF=0: PC ← dir | - | direct jump |
| `B0h` | `IN AX, [KBD]` | 1 | AX ← keyboard queue | - | I/O (KBD port) |
| `B1h` | `IN BX, [KBD]` | 1 | BX ← keyboard queue | - | I/O (KBD port) |
| `B2h` | `IN CX, [KBD]` | 1 | CX ← keyboard queue | - | I/O (KBD port) |
| `B3h` | `IN DX, [KBD]` | 1 | DX ← keyboard queue | - | I/O (KBD port) |
| `B4h` | `OUT [LCD], AX` | 1 | LCD ← AX | - | I/O (LCD port) |
| `B5h` | `OUT [LCD], BX` | 1 | LCD ← BX | - | I/O (LCD port) |
| `B6h` | `OUT [LCD], CX` | 1 | LCD ← CX | - | I/O (LCD port) |
| `B7h` | `OUT [LCD], DX` | 1 | LCD ← DX | - | I/O (LCD port) |
| `C0h` | `LOAD AX, [BX]` | 1 | AX ← M[BX] | - | register indirect (BX), A8 = 0 |
| `C1h` | `LOAD BX, [BX]` | 1 | BX ← M[BX] | - | register indirect (BX), A8 = 0 |
| `C2h` | `LOAD CX, [BX]` | 1 | CX ← M[BX] | - | register indirect (BX), A8 = 0 |
| `C3h` | `LOAD DX, [BX]` | 1 | DX ← M[BX] | - | register indirect (BX), A8 = 0 |
| `C8h` | `STORE [BX], AX` | 1 | M[BX] ← AX | - | register indirect (BX), A8 = 0 |
| `C9h` | `STORE [BX], BX` | 1 | M[BX] ← BX | - | register indirect (BX), A8 = 0 |
| `CAh` | `STORE [BX], CX` | 1 | M[BX] ← CX | - | register indirect (BX), A8 = 0 |
| `CBh` | `STORE [BX], DX` | 1 | M[BX] ← DX | - | register indirect (BX), A8 = 0 |
<!-- ISA:FIN -->

### Addressing modes

The mode tells where the operand is, and the last column of the ISA table
gives it for every opcode. Every instruction starts with `F1`–`F5` (fetch)
and `D1` (decode); 2-byte instructions add `D2`–`D6`, which leave the
second byte in `IR.op`. The last column counts the total micro-operations,
measured on the workbook.

| Mode | Syntax | Bytes | Effective address | EXECUTE and STORE | Micro-ops |
|---|---|:---:|---|---|:---:|
| Implicit | `HLT` · `NOP` | 1 | None: the whole operation is in the opcode | `HLT`: `E1` stops the clock. `NOP`: `E1` and `S1`, with no effect | 7 · 8 |
| Immediate | `MOV reg, imm` · `ADD`, `SUB`, `CMP`, `AND`, `OR` and `XOR reg, imm` | 2 | None: the data is the second byte, in `IR.op` | `MOV`: `E1` without the ALU and `S1 reg ← IR.op`. ALU: `E1 TMP1 ← reg`, `E2 TMP2 ← IR.op`, `E3 ALU` and `S1 reg ← ALU` | 13 · 15 |
| Register | `MOV reg, reg` · `ADD reg, reg` and the rest · `INC`, `DEC` and `NOT reg` | 1 | None: the operands are registers | `MOV`: `E1` without the ALU and `S1 dst ← src`. ALU: `E1 TMP1 ← dst`, `E2 TMP2 ← src`, `E3 ALU` and `S1 dst ← ALU`. `INC`, `DEC` and `NOT`: `E1 TMP1 ← reg`, `E2 ALU` and `S1 reg ← ALU` | 8 · 10 · 9 |
| Direct, with A8 | `LOAD reg, [addr]` · `STORE [addr], reg` | 2 | `A8 × 100h + IR.op`, with A8 in bit 2 of the opcode: `000h`–`1FFh` | `E1 MAR ← (A8, IR.op)`. `LOAD`: `E2 MDR ← M[MAR]` (`MEM_R`) and `S1 reg ← MDR`. `STORE`: `E2 MDR ← reg` and `S1 M[MAR] ← MDR` (`MEM_W`) | 14 |
| Indirect through BX | `LOAD reg, [BX]` · `STORE [BX], reg` | 1 | `BX`, with A8 = 0: `000h`–`0FFh` | `E1 MAR ← BX` through the address path; `E2` and `S1` as in direct mode | 9 |
| Jump | `JMP addr` · `JZ`, `JNZ`, `JC`, `JNC`, `JS` and `JNS addr` | 2 | `IR.op`, 8 bits: the new PC, in `00h`–`FFh` | `JMP`: `E1 PC ← IR.op`. Conditional: `E1` checks the flag and `E2 PC ← IR.op` only if it holds. `S1`, no write | 13 · 14 |
| Port | `IN reg, [KBD]` · `OUT [LCD], reg` | 1 | The port is implicit in the opcode: `KBD` = `00h` and `LCD` = `01h` | `E1 MAR ← port`. `IN`: `E2 MDR ← KBD` (`IO_R`) and `S1 reg ← MDR`. `OUT`: `E2 MDR ← reg` and `S1 LCD ← MDR` (`IO_W`) | 9 |

**A program with all seven modes.** Type it in the editor and run it with
**LOAD** and **RUN**:

```asm
        MOV BX, 40h        ; 000  11 40  immediate: BX ← 40h
        LOAD AX, [BX]      ; 002  C0     indirect through BX: AX ← M[040h] = 20h
        LOAD DX, [140h]    ; 003  27 40  direct, A8 = 1: DX ← M[140h] = 21h
        ADD AX, DX         ; 005  36     register: AX ← 20h + 21h = 41h
        STORE [041h], AX   ; 006  28 41  direct, A8 = 0: M[041h] ← 41h
        OUT [LCD], AX      ; 008  B4     port: the LCD shows «A» (41h)
        JMP fin            ; 009  A0 0D  jump: PC ← 0Dh
        MOV AX, 0FFh       ; 00B  10 FF  not executed
fin:    HLT                ; 00D  00     implicit
        ORG 40h
        DB 20h             ; 040
        ORG 140h
        DB 21h             ; 140, in page 10
```

On reaching `HLT`: `AX = 41h`, `BX = 40h`, `CX = 0`, `DX = 21h`,
`M[041h] = 41h` and the LCD shows `A`. `JMP` skips `MOV AX, 0FFh`, so AX
keeps 41h. That is 8 instructions and 89 micro-operations
(13 + 9 + 14 + 10 + 14 + 9 + 13 + 7), with 3 page faults, in pages 0, 2
and 10, and no evictions. In all 89 steps, each bus has at most one driver
and no control word breaks the rules.

---

## 10. Assembler

A **two-pass** assembler (the first pass computes addresses and labels, the
second resolves operands and writes the bytes).

```
[label:] instruction [operand[, operand]] [; comment]
```

- Registers: `AX`, `BX`, `CX` and `DX`, reserved names.
- Numbers: `12` (decimal), `0Ch` or `0x0C` (hexadecimal), `1010b` (binary),
  `-1` (two's complement).
- Memory: `[80h]`, `[1A0h]` or `[label]`, anywhere in the `000h`–`1FFh`
  virtual space; from `100h` on, the assembler sets the A8 bit in the
  opcode.
- Jump targets and instructions: `000h`–`0FFh` (the PC is 8 bits wide).
- Directives: `ORG n` (continue at address `n`, up to `1FFh`) and
  `DB a, b, …` (data bytes).
- Indirect through BX: `LOAD reg, [BX]` and `STORE [BX], reg`, 1 byte each;
  the address is BX, in `000h`–`0FFh`. Only BX can be the base: `[AX]`,
  `[CX]` and `[DX]` give an error.
- x86 aliases: `MOV reg, [addr]` = `LOAD`, `MOV [addr], reg` = `STORE`
  (also with `[BX]`), `JE` = `JZ`, `JNE` = `JNZ`.
- I/O: `IN reg, [KBD]` and `OUT [LCD], reg`; `KBD` and `LCD` are reserved
  names.

Detected errors: unknown instruction, unsupported operand combination (for
example `MOV CX, CX`), `INC`, `DEC` or `NOT` without a register, reserved name
used as a label, value that does not fit in 8 bits, repeated or undefined
label (labels are case-insensitive), overlapping bytes, address outside
`000h`–`1FFh`, and code or jump outside `000h`–`0FFh`.

### Didactic C/C++ subset

The **C++ (subconjunto)** sheet translates a **small subset of C/C++** into
assembly for this ISA. **It is not a C++ compiler** and it uses no external
programs: the translator lives in the workbook itself (`ModCSubset`). The
assembly it produces goes the usual way: it is copied to the simulator's
editor, and LOAD assembles it and loads it into the virtual pages.

| Supported | How |
|---|---|
| Types | `int`, `char`, `unsigned char` and `uint8_t`, all **8-bit unsigned** (0–255) |
| Declarations | `int x;` or `int x = expr;`, one per line and outside `if` and `while`. They are initialised when they run (to 0 if no value is given) |
| Assignments | `x = expr;` · `x += expr;` · `x -= expr;` · `x++;` · `x--;` · `++x;` · `--x;` |
| Expressions | Values joined with `+` and `-`. A value is a variable or a number from 0 to 255 (decimal or `0x..`) |
| Conditions | `a == b`, `a != b`, `a < b`, `a > b`, `a <= b`, `a >= b`: unsigned, one comparison per condition |
| Control | `if (…) { … } else { … }` and `while (…) { … }`, with the `{` on the same line |
| Program | `int main() { … }` is optional; `return 0;` ends the program (`HLT`); comments with `//` |

It does not support `for`, `do`, `switch`, `break`, functions, pointers,
arrays, `*`, `/`, `%`, `&&`, `||`, strings or input/output (`cin`, `cout`,
`printf`). Each of them gives an error with its line, which is marked in red.

**How it translates.**

- Arithmetic is modulo 256: `255 + 1 = 0` and `0 - 1 = 255`.
- Variables are global and live at `100h`, `101h`… (page 8), up to 32.
- `AX` accumulates the result and `BX` holds the second operand; `CX` and
  `DX` are not used.
- Each condition is a `CMP` followed by an unsigned jump, which goes to the
  end of the block (or to the `else`) when the condition is false:

  | Condition | Instructions |
  |---|---|
  | `a == b` | `CMP a, b` · `JNZ` |
  | `a != b` | `CMP a, b` · `JZ` |
  | `a < b` | `CMP a, b` · `JNC` |
  | `a >= b` | `CMP a, b` · `JC` |
  | `a > b` | `CMP b, a` · `JNC` |
  | `a <= b` | `CMP b, a` · `JC` |

- The generated assembly must fit in the **40 lines** of the simulator's
  editor (about 15 to 20 statements). If it does not fit, the error says so.

Example *while: suma de 1 a n*, one of the three on the sheet:

```c
int main() {
    int n = 5;
    int i = 1;
    int suma = 0;
    while (i <= n) {
        suma += i;
        i++;
    }
    return 0;
}
```

It becomes 19 instructions (34 bytes). Each comment carries the C line it
comes from:

```asm
MOV AX, 5    ; 3: int n = 5;
STORE [100h], AX
MOV AX, 1    ; 4: int i = 1;
STORE [101h], AX
MOV AX, 0    ; 5: int suma = 0;
STORE [102h], AX
L1: LOAD AX, [100h]    ; 6: while (i <= n) {
LOAD BX, [101h]
CMP AX, BX
JC L2
LOAD AX, [102h]    ; 7: suma += i;
LOAD BX, [101h]
ADD AX, BX
STORE [102h], AX
LOAD AX, [101h]    ; 8: i++;
INC AX
STORE [101h], AX
JMP L1    ; 9: }
L2: HLT    ; fin del programa
```

When it reaches `HLT`, `suma` (`102h`) is 15 and `i` (`101h`) is 6. The
sheet's buttons are **Abrir** (open an example), **Compilar** (translate
only), **Compilar y cargar** (translate, copy the assembly to the editor and
press LOAD) and **Variables** (read the values in memory without counting
accesses).

---

## 11. Catalog programs and traces

The disk **catalog** stores the workbook's programs and the user's own, and
it is edited from the sheet ([CRUD editor](#catalog-crud-editor)). The
built-in ones:

| Program | What it shows |
|---|---|
| 1. Multiplicación por sumas sucesivas | Loop with `CMP` + `JZ` (trace below) |
| 2. c = a + b | The example from the *Conexión con C++ y ASM* slide |
| 3. Mayor de dos números | `CMP` + `JC` |
| 4. Suma de un arreglo con [BX] | Register-indirect addressing: `LOAD DX, [BX]` in a loop and `STORE [BX], AX` (trace below) |
| Programa 1 · A x B con CX y DX (desborde) | The four registers, a countdown loop (`DEC CX` + `JNZ`) and overflow (`CF`) |
| Programa 2 · Eco del teclado en el LCD | Polling with `IN`, echo with `OUT` and the 8-byte queue |
| Programa 3 · Fallos de página y caché (FIFO/LRU) | More pages than frames: replacement, write-back and caches |
| Programa 4 · Presión del swap (16 páginas) | All 16 swap pages with 7 frames: write-back and a full swap |
| Programa 5 · Del teclado al swap (write-back) | A key read by `IN` up to the swap, stage by stage: dirty page and write-back |
| Programa 6 · Recorridos de la caché (L1/L2/RAM) | Every reachable L1I, L1D, L2 and RAM case: fills, hits, write-through, LRU and inclusion |
| Programa 7 · Demostración de todos los componentes | One short pass through every block of the simulator, with its coverage matrix |

**The programs the assignment requires** (section 3.2) are three:

- *Programa 1 · A x B con CX y DX (desborde)*;
- *Programa 2 · Eco del teclado en el LCD*;
- *Programa 3 · Fallos de página y caché (FIFO/LRU)*.

Programs 4 to 7 are extra demonstrations (#112–#115); examples 1 to 3 are
classroom examples and example 4 shows indirect addressing through BX. The
automated tests load each program by name and
check its results and that the bus rules hold on every run.

**What was kept and what was removed (#115).** The catalog review removed
two examples that added nothing:

- *4. Cuenta regresiva* (countdown): the `DEC` + `JNZ` loop is already in
  programs 1 and 2 (number 4 now belongs to *4. Suma de un arreglo con
  [BX]*, from EF-22);
- *5. Fibonacci hasta desbordar 8 bits*: the overflow with `ADD` + `JC` is
  already in program 1.

Their code is still in release v2.1.0 and in the history. These were kept:

- **example 1**, even though program 1 also multiplies: it is the default
  program, it has the hand trace below and the one in the document, and
  many tests use it;
- **example 2**: it is the *Conexión con C++ y ASM* slide example;
- **example 3**: it is the only assembly example with `CMP` and `JC`;
- the three rubric programs and demonstrations 4 to 7.

Programs the user saves belong to their workbook: *Restore examples* leaves
them alone.

### Catalog CRUD editor

The disk panel creates, opens, edits, saves, deletes and runs programs
without leaving the sheet. Each change saves the workbook, so it is still
there after closing and reopening it.

| Button | What it does |
|---|---|
| **New** | Empties the editor and the *Save as* name. With unsaved changes, the first click only warns and the second one, or **Confirm**, discards them |
| **Open** | Copies the chosen program to the editor and puts its name in *Save as* |
| **Save** | Stores the editor under the *Save as* name. If it already exists (a workbook example or one of your programs), it asks before replacing it |
| **Delete** | Asks and, with **Confirm**, removes the chosen program. A workbook example can be deleted too |
| **Restore examples** | Asks and, with **Confirm**, brings back the 11 factory examples, with their text and their order. Your programs stay |
| **Assemble & Run** | Assembles the editor, loads it and starts RUN in one click. With an error it loads nothing and marks the line in red |
| **Confirm** / **Cancel** | They appear in the last row of the panel, with the question, only when there is something to confirm. **Cancel** leaves everything as it was |

- **No dialogs.** The question lives on the sheet: a `MsgBox` would block
  the automated tests.
- **Cancelling by accident.** Any other catalog button, choosing another
  program or typing in the editor cancels the pending question.
- **Edited examples.** An example saved with other text says `edited` in the
  *Origin* column, in amber, and the catalog title counts them. **Restore
  examples** uses a factory copy hidden in the `_Ejemplos` sheet: the
  workbook gets it when it is generated and nothing changes it.
- **Assembling without running.** STEP and STEP INSTR still work after a
  plain **Load** or **LOAD**.
- **Tests:** section 51 of `build/Verificar.ps1` goes through the whole
  cycle, closes and reopens the workbook, and compares the restored examples
  with those of a new workbook, text and bytes.

### Repeated-addition multiplication (example 1)

`PROD = NUM1 × NUM2` with `NUM1 = 5` and `NUM2 = 3`: a loop that subtracts 1
from `NUM2` and adds `NUM1` to the product until `NUM2` reaches zero.

```asm
        MOV AX, 0          ; 00: 10 00   partial product = 0
        STORE [PROD], AX   ; 02: 28 82
bucle:  LOAD BX, [NUM2]    ; 04: 21 81   BX = turns left
        CMP BX, 0          ; 06: 51 00   ZF = 1 when it reaches 0
        JZ fin             ; 08: A1 16
        DEC BX             ; 0A: 65
        STORE [NUM2], BX   ; 0B: 29 81
        LOAD AX, [PROD]    ; 0D: 20 82
        LOAD BX, [NUM1]    ; 0F: 21 80
        ADD AX, BX         ; 11: 34      PROD = PROD + NUM1
        STORE [PROD], AX   ; 12: 28 82
        JMP bucle          ; 14: A0 04
fin:    HLT                ; 16: 00

        ORG 80h            ; data
NUM1:   DB 5               ; 80: 05
NUM2:   DB 3               ; 81: 03
PROD:   DB 0               ; 82: 00  -> ends at 0Fh (15)
```

Register trace at the end of each instruction, generated in English by
running the program in the workbook (`build\Exportar-Doc.ps1`):

<!-- TRAZA:INICIO -->
| # | Addr | Instruction | Cycles | PC | AX | BX | ZF | CF | SF | OF | Effect |
|---:|:---:|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|:---:|---|
| 1 | `00h` | `MOV AX, 00h` | 13 | 02h | 0 | 0 | 0 | 0 | 0 | 0 | - |
| 2 | `02h` | `STORE [082h], AX` | 14 | 04h | 0 | 0 | 0 | 0 | 0 | 0 | M[082h] = 00h |
| 3 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 0 | 3 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 4 | `06h` | `CMP BX, 00h` | 15 | 08h | 0 | 3 | 0 | 0 | 0 | 0 | flags only |
| 5 | `08h` | `JZ 16h` | 14 | 0Ah | 0 | 3 | 0 | 0 | 0 | 0 | no jump |
| 6 | `0Ah` | `DEC BX` | 9 | 0Bh | 0 | 2 | 0 | 0 | 0 | 0 | - |
| 7 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 0 | 2 | 0 | 0 | 0 | 0 | M[081h] = 02h |
| 8 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 0 | 2 | 0 | 0 | 0 | 0 | AX = M[082h] |
| 9 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 0 | 5 | 0 | 0 | 0 | 0 | BX = M[080h] |
| 10 | `11h` | `ADD AX, BX` | 10 | 12h | 5 | 5 | 0 | 0 | 0 | 0 | - |
| 11 | `12h` | `STORE [082h], AX` | 14 | 14h | 5 | 5 | 0 | 0 | 0 | 0 | M[082h] = 05h |
| 12 | `14h` | `JMP 04h` | 13 | 04h | 5 | 5 | 0 | 0 | 0 | 0 | jumps to 04h |
| 13 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 5 | 2 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 14 | `06h` | `CMP BX, 00h` | 15 | 08h | 5 | 2 | 0 | 0 | 0 | 0 | flags only |
| 15 | `08h` | `JZ 16h` | 14 | 0Ah | 5 | 2 | 0 | 0 | 0 | 0 | no jump |
| 16 | `0Ah` | `DEC BX` | 9 | 0Bh | 5 | 1 | 0 | 0 | 0 | 0 | - |
| 17 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 5 | 1 | 0 | 0 | 0 | 0 | M[081h] = 01h |
| 18 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 5 | 1 | 0 | 0 | 0 | 0 | AX = M[082h] |
| 19 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 5 | 5 | 0 | 0 | 0 | 0 | BX = M[080h] |
| 20 | `11h` | `ADD AX, BX` | 10 | 12h | 10 | 5 | 0 | 0 | 0 | 0 | - |
| 21 | `12h` | `STORE [082h], AX` | 14 | 14h | 10 | 5 | 0 | 0 | 0 | 0 | M[082h] = 0Ah |
| 22 | `14h` | `JMP 04h` | 13 | 04h | 10 | 5 | 0 | 0 | 0 | 0 | jumps to 04h |
| 23 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 10 | 1 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 24 | `06h` | `CMP BX, 00h` | 15 | 08h | 10 | 1 | 0 | 0 | 0 | 0 | flags only |
| 25 | `08h` | `JZ 16h` | 14 | 0Ah | 10 | 1 | 0 | 0 | 0 | 0 | no jump |
| 26 | `0Ah` | `DEC BX` | 9 | 0Bh | 10 | 0 | 1 | 0 | 0 | 0 | - |
| 27 | `0Bh` | `STORE [081h], BX` | 14 | 0Dh | 10 | 0 | 1 | 0 | 0 | 0 | M[081h] = 00h |
| 28 | `0Dh` | `LOAD AX, [082h]` | 14 | 0Fh | 10 | 0 | 1 | 0 | 0 | 0 | AX = M[082h] |
| 29 | `0Fh` | `LOAD BX, [080h]` | 14 | 11h | 10 | 5 | 1 | 0 | 0 | 0 | BX = M[080h] |
| 30 | `11h` | `ADD AX, BX` | 10 | 12h | 15 | 5 | 0 | 0 | 0 | 0 | - |
| 31 | `12h` | `STORE [082h], AX` | 14 | 14h | 15 | 5 | 0 | 0 | 0 | 0 | M[082h] = 0Fh |
| 32 | `14h` | `JMP 04h` | 13 | 04h | 15 | 5 | 0 | 0 | 0 | 0 | jumps to 04h |
| 33 | `04h` | `LOAD BX, [081h]` | 14 | 06h | 15 | 0 | 0 | 0 | 0 | 0 | BX = M[081h] |
| 34 | `06h` | `CMP BX, 00h` | 15 | 08h | 15 | 0 | 1 | 0 | 0 | 0 | flags only |
| 35 | `08h` | `JZ 16h` | 14 | 16h | 15 | 0 | 1 | 0 | 0 | 0 | ZF=1: jumps to 16h |
| 36 | `16h` | `HLT` | 7 | 17h | 15 | 0 | 1 | 0 | 0 | 0 | end |

Total: 36 instructions, 470 clock cycles.
<!-- TRAZA:FIN -->

### Array sum with [BX] (example 4)

From the catalog: *4. Suma de un arreglo con [BX]* (array sum with `[BX]`).
It adds the 5 bytes of `ARR`, walking through them with BX as a pointer: it
is the example of indirect addressing.

```asm
        MOV AX, 0      ; suma = 0
        MOV BX, ARR    ; BX apunta al primero (80h)
        MOV CX, 5      ; 5 elementos
bucle:  LOAD DX, [BX]  ; DX = M[BX] (indirecto)
        ADD AX, DX     ; suma += elemento
        INC BX         ; siguiente elemento
        DEC CX
        JNZ bucle
        STORE [BX], AX ; BX = 85h = SUMA
        HLT

        ORG 80h
ARR:    DB 3, 7, 12, 20, 9
SUMA:   DB 0
```

**Result, computed by hand.** 3 + 7 + 12 + 20 + 9 = 51 (`33h`). When the
loop ends, BX has gone past the last element (`84h`) to `85h`, which is
`SUMA`, so `STORE [BX], AX` stores the result there.

| At `HLT` | Value |
|---|---|
| `SUMA` (`085h`) | 51 |
| AX · BX · CX · DX | 51 · `85h` (133) · 0 · 9 |
| Flags | ZF = 1 (the last `DEC CX`), CF = SF = OF = 0 |
| Instructions | 30: 3 `MOV`, 5 rounds of 5, `STORE` and `HLT` |
| Micro-operations | 310 = 3 × 13 + 5 × (9 + 10 + 9 + 9 + 14) + 9 + 7 |
| Page faults | 2: page 0 (code) and page 4 (`080h`–`09Fh`), brought in by the first `LOAD DX, [BX]` |

Section 52 of `Verificar.ps1` runs this example against the table and
checks every micro-operation of `LOAD AX, [BX]` and `STORE [BX], CX`: the
`E1 MAR ← BX` along its path, with `En_BX` and `Ld_MAR` in the control word.
It also checks that the data accesses and the page fault are the same as
with a direct access, and the bus rules (0 violations and 0 collisions).

### Program 1 · A x B with CX and DX (overflow)

`PROD = A × B` by repeated addition, with a **countdown loop**: `AX = A`,
`BX = B`, `CX` = turns left and `DX` = product. `CX` starts at `B` and goes
down with `DEC CX`; `JNZ` repeats the loop until it reaches 0. It is the
arithmetic program «with decreasing loops using CX and JNZ jumps» required by
the Final exam. If an addition goes past 255 it jumps out with `JC`: `PROD`
keeps the sum modulo 256, `DESB = 1` and `CF = 1`.

With `B = 0`, `CMP CX, 0` and `JZ` skip the loop. Without that guard,
`DEC CX` would go from `00h` to `FFh` and the loop would run 256 times.

```asm
        LOAD AX, [A]       ; AX = A
        LOAD BX, [B]       ; BX = B
        MOV CX, BX         ; CX = turns left
        MOV DX, 0          ; DX = product
        CMP CX, 0          ; B = 0: no turns
        JZ fin
bucle:  ADD DX, AX         ; CF = 1 if it goes past 255
        JC desborde
        DEC CX             ; ZF = 1 at 0; CF unchanged
        JNZ bucle          ; turns left
        JMP fin
desborde: MOV AX, 1        ; MOV changes no flag
        STORE [DESB], AX
fin:    STORE [PROD], DX
        HLT

        ORG 80h
A:      DB 12
B:      DB 10
PROD:   DB 0
DESB:   DB 0
```

| Input | Result at `HLT` |
|---|---|
| `A = 12`, `B = 10` | `AX = 12`, `BX = 10`, `CX = 0`, `DX = 120`; `PROD = 120`, `DESB = 0`, `CF = 0` |
| `A = 30`, `B = 10` (30 written to `080h` after LOAD) | the ninth addition gives 270: `AX = 1`, `CX = 2` (2 turns were left), `DX = 14`; `PROD = 14`, `DESB = 1`, `CF = 1` |
| `A = 12`, `B = 0` (0 written to `081h` after LOAD) | no turns: `CX = 0`, `DX = 0`; `PROD = 0`, `DESB = 0`, `CF = 0` |

### Program 2 · Keyboard echo on the LCD

Reads `CANT` keys from the keyboard queue and echoes them on the LCD. `IN`
returns `00h` on an empty queue and sets no flag, so `CMP` + `JZ` keep
waiting.

```asm
        LOAD CX, [CANT]    ; CX = keys to read
espera: IN AX, [KBD]       ; 00h if the queue is empty
        CMP AX, 0
        JZ espera          ; empty: keep waiting
        OUT [LCD], AX      ; echo on the LCD
        DEC CX             ; ZF = 1 when done
        JNZ espera
        HLT

        ORG 80h
CANT:   DB 8
```

- **8 keys** (`ABCDEFGH` in the queue): the LCD shows `ABCDEFGH`, the cursor
  wraps back to `E8h` and the queue ends empty.
- **9 keys** (`CANT = 9`): typing `ABCDEFGHI` into the empty queue lets 8 in
  and visibly rejects the ninth (`Queue full (8 of 8)`). The program echoes
  the 8 and keeps waiting; the ninth is typed again once there is room and
  appears at LCD position 0 (`IBCDEFGH`).

### Program 3 · Page faults and cache misses (#30)

From the catalog: *Programa 3 · Fallos de página y caché (FIFO/LRU)*. It
walks twice over 8 virtual pages (code in page 0 and data in pages 1–6 and
8) with only 7 pageable frames, so frames must be replaced. Page 4 is
written (`STORE`), so one victim goes back to the swap. With FIFO the code
page, which entered first, is evicted as well and has to be brought back.
LRU keeps it because every fetch uses it.

```asm
        MOV CX, 2          ; 00   two turns
vuelta: LOAD AX, [020h]    ; 02   page 1
        LOAD BX, [021h]    ; 04   same line: L1D hits
        LOAD AX, [040h]    ; 06   page 2
        LOAD AX, [060h]    ; 08   page 3
        STORE [080h], BX   ; 0A   page 4 (D = 1)
        LOAD AX, [0A0h]    ; 0C   page 5
        LOAD AX, [0C0h]    ; 0E   page 6: the 7 frames are full
        LOAD AX, [100h]    ; 10   page 8: a page must be replaced
        DEC CX             ; 12
        JNZ vuelta         ; 13
        HLT                ; 15
```

Data: `020h` = 11h, `021h` = 22h, `040h` = 33h, `060h` = 44h,
`0A0h` = 55h, `0C0h` = 66h and `100h` = 77h. At the end, AX = 77h,
BX = 22h, CX = 0 and `M[080h]` = 22h.

**Accesses.** Each `LOAD` or `STORE` makes 3 (opcode, operand and data),
`DEC` 1 and `JNZ` 2, so one turn adds up to 27 accesses. With `MOV CX, 2`
(2) and `HLT` (1) there are 57 accesses and 57 translations: 41 instruction
fetches, 14 data reads and 2 writes.

**Page faults** (lowest-numbered free frame; if none is free, the policy's
victim):

| Turn | FIFO | LRU | Clock |
|---|---|---|---|
| 1 | P0–P6 enter M0–M6 (7 faults, no eviction). P8 → M0, evicts P0 (the oldest). The fetch of `DEC` (`012h`) faults: P0 → M1, evicts P1 | P0–P6 enter M0–M6. P8 → M1, evicts P1 (P0 was just used by the fetch) | P0–P6 enter M0–M6. P8: the hand goes round setting `R = 0` and comes back to M0: P8 → M0, P0 leaves. The fetch of `012h` faults: P0 → M1 (P1 leaves) |
| 2 | P1 → M2 (P2 leaves), P2 → M3 (P3 leaves), P3 → M4 (P4 leaves, dirty: write-back), P4 → M5 (P5 leaves), P5 → M6 (P6 leaves), P6 → M0 (P8 leaves), P8 → M1 (P0 leaves) and once more P0 → M2 at `012h` (P1 leaves) | P1 → M2 (P2 leaves), P2 → M3 (P3 leaves), P3 → M4 (P4 leaves, dirty: write-back), P4 → M5 (P5 leaves), P5 → M6 (P6 leaves), P6 → M1 (P8 leaves), P8 → M2 (P1 leaves) | P1 → M2 (P2 leaves), P2 → M3 (P3 leaves), P3 → M4 (P4 leaves, dirty: write-back), P4 → M5 (P5 leaves), P5 → M6 (P6 leaves). P6: another round setting `R = 0`; P6 → M0 (P8 leaves). P8: M1 holds P0 with `R = 1` (second chance), so P8 → M2 (P1 leaves). The hand ends on M3 |
| **Total** | **17 faults, 10 evictions, 1 write-back** | **15 faults, 8 evictions, 1 write-back** | **16 faults, 9 evictions, 1 write-back** |

**Caches** (hits/misses; rules of the [cache hierarchy](#7-cache-hierarchy)).
Every page entering a frame invalidates that frame's lines, so no data is
ever found again in L2:
- **L1I:** the code takes lines `00h`, `08h` and `10h`, and each turn enters
  all three: 3 misses per turn. With FIFO, in addition, P8 enters the code's
  frame, line `10h` is invalidated and the fetch of `012h` misses again: one
  more miss per turn. FIFO gives **33/8** and LRU **35/6** over 41 fetches.
- **L1D:** 16 accesses (14 reads and 2 writes). Only `021h` hits, right after
  `020h` in the same line, once per turn: **2/14** with both policies.
- **L2:** receives every L1 read miss and every write. With FIFO,
  8 + 12 + 2 = 22; with LRU, 6 + 12 + 2 = 20. No access hits: data lines are
  invalidated when their frame changes, and the code's line `00h` has
  already left L2 by LRU when the loop comes back. **0/22** and **0/20**.
- **RAM:** one line read per L2 read miss (20 with FIFO and 18 with LRU) and
  2 bytes written (write-through).

| After LOAD | Faults | Evictions | Write-back | L1I | L1D | L2 | RAM (lines / bytes) |
|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 | 33/8 | 2/14 | 0/22 | 20 / 2 |
| LRU | 15 | 8 | 1 | 35/6 | 2/14 | 0/20 | 18 / 2 |

Every measurement starts with LOAD: RESET keeps in the swap what the
previous turn wrote and does not repeat the same starting data. Section 30
of `Verificar.ps1` loads the program, runs it with each policy and compares
these counters, and also checks the bus rules of #15 (0 violations).

### Program 4 · Swap pressure (16 pages) (#112)

From the catalog: *Programa 4 · Presión del swap (16 páginas)*.

- The code takes pages 0 and 1 (`000h`–`03Ch`).
- It writes one byte at the first address of each page from 2 to 15: page
  *k* gets *k*·11h, from `22h` at `040h` to `FFh` at `1E0h`.
- That is **all 16 swap pages for 7 pageable frames**: frame 7 is for I/O and
  holds no pages.
- At the end it reads pages 2 and 8 again, which had already left the RAM.

```asm
        MOV AX, 22h
        STORE [040h], AX  ; página 2
        MOV AX, 33h
        STORE [060h], AX  ; página 3
        ...               ; one MOV / STORE pair per page, up to 15
        MOV AX, 0FFh
        STORE [1E0h], AX  ; página 15: la última del swap
        LOAD BX, [040h]   ; página 2 otra vez: vuelve del swap
        LOAD CX, [100h]   ; página 8 otra vez
        HLT
```

**Accesses.** Each `MOV` makes 2 (opcode and operand), each `STORE` and each
`LOAD` 3, and `HLT` 1. In total, 14 × 2 + 14 × 3 + 2 × 3 + 1 = **77
translations**.

**Page faults** (lowest-numbered free frame; if there is none, the policy's
victim):

- **The first seven fill frames 0–6:** page 0 (code) and pages 2–7.
- **From page 8 on, every new page needs a victim.** Pages 2–11 were written
  (`D = 1`) and leave before the end, so each goes back to the swap with a
  write-back. That makes **10 write-backs with both policies**.
- **FIFO also evicts code.** It evicts page 0 twice: the first time while the
  code is still running on it, so its fetch at `01Ch` faults. It also evicts
  page 1 when `LOAD BX` brings page 2 back, so the next fetch faults. Total:
  **20 faults and 13 evictions**.
- **LRU keeps the code page in use.** Page 0 only leaves once it is no
  longer used, and page 1 never does. Total: **18 faults and 11 evictions**.
- **Clock gives a second chance.** The hand's first round leaves `R = 0`
  everywhere, so at first it behaves like FIFO and evicts the code. But at
  fault 18 code page 1 has `R = 1` and is saved. Total: **19 faults and 12
  evictions**, between FIFO and LRU (table below).
- **`LOAD BX, [040h]` proves the write-back:** page 2 is no longer in RAM and
  comes back from the swap with the `22h` written to it. The three policies
  end with `BX = 22h`, `CX = 88h` and `AX = FFh`.

| After LOAD | Faults | Evictions | Write-backs | Translations | Pages in RAM at `HLT` |
|---|:---:|:---:|:---:|:---:|---|
| FIFO | 20 | 13 | 10 | 77 | 1, 2, 8 and 12–15 (12–15 with `D = 1`) |
| LRU | 18 | 11 | 10 | 77 | 1, 2, 8 and 12–15 (12–15 with `D = 1`) |
| Clock | 19 | 12 | 10 | 77 | 1, 2, 8 and 12–15 (12–15 with `D = 1`) |

**Clock, fault by fault** (computed by hand: M = frame; the hand, after the
fault):

| # | Access | Page → frame | Victim | Write-back | Hand |
|---:|---|---|---|:---:|:---:|
| 1 | fetch of `000h` | P0 → M0 | — (free frame) | — | 0 |
| 2–7 | `STORE` to pages 2–7 | P2 → M1 … P7 → M6 | — (free frames) | — | 0 |
| 8 | `STORE [100h]` | P8 → M0 | P0, after a round that leaves `R = 0` in M0–M6 | no | 1 |
| 9 | fetch of `01Ch` | P0 → M1 | P2 | yes | 2 |
| 10 | `STORE [120h]` | P9 → M2 | P3 | yes | 3 |
| 11 | fetch of `020h` | P1 → M3 | P4 | yes | 4 |
| 12 | `STORE [140h]` | P10 → M4 | P5 | yes | 5 |
| 13 | `STORE [160h]` | P11 → M5 | P6 | yes | 6 |
| 14 | `STORE [180h]` | P12 → M6 | P7 | yes | 0 |
| 15 | `STORE [1A0h]` | P13 → M0 | P8, after another round with `R = 0` in M0–M6 | yes | 1 |
| 16 | `STORE [1C0h]` | P14 → M1 | P0 | no | 2 |
| 17 | `STORE [1E0h]` | P15 → M2 | P9 | yes | 3 |
| 18 | `LOAD BX, [040h]` | P2 → M4 | P10 (in M3, code page 1 has `R = 1`: second chance) | yes | 5 |
| 19 | `LOAD CX, [100h]` | P8 → M5 | P11 | yes | 6 |

**The swap only receives a page when it leaves the RAM.** At `HLT`, the first
byte of pages 2–15 in the swap is `22 33 44 55 66 77 88 99 AA BB 00 00 00 00`:
pages 12–15 are still modified in RAM (`CC DD EE FF`). RESET first sends the
pages with `D = 1` back to the swap, and then the swap is full: the code in
pages 0 and 1 and `22 … BB CC DD EE FF` in the others. The RAM is left
empty.

**Limits.** The swap holds 512 B, that is 16 pages: **there is no page 16**,
and nothing makes it grow.

- The assembler rejects `STORE [200h], AX` (*Dirección fuera del espacio
  virtual (máxima 1FFh)*) and `ORG 200h`.
- It also rejects code outside `000h`–`0FFh` (*El código debe ir en
  000h-0FFh*).
- A failed LOAD leaves no program loaded.
- A running program cannot ask for a higher address either: an instruction
  only carries 8 address bits plus the A8 bit, so the highest address is
  `1FFh`.

To watch it: **Load** program 4, choose the *Policy* and press RUN (or STEP
INSTR) with the **Disco** view, which shows the swap and the frame table. At
`HLT`, compare the swap with the table, then press RESET.

Section 41 of `Verificar.ps1` checks the counters, the pages in RAM, the swap
bytes before and after RESET, and the limits. Section 53 checks this table
under Clock, fault by fault, and the one of program 3. Section 37 runs it
with RUN: 413 micro-operations.

### Program 5 · From the keyboard to the swap (write-back) (#113)

From the catalog: *Programa 5 · Del teclado al swap (write-back)*. It
follows **one real key** from the keyboard queue to the swap along the path
that exists in the simulator; there is no shortcut from the keyboard to the
disk. It reuses program 4's pressure with a byte that comes in through `IN`.

```asm
espera: IN AX, [KBD]      ; 00h si la cola está vacía
        CMP AX, 0
        JZ espera         ; vacía: seguir esperando
        STORE [040h], AX  ; página 2: la tecla, solo en RAM
        MOV BX, 33h
        STORE [060h], BX  ; página 3
        ...               ; one STORE per page, up to page 7
        STORE [100h], BX  ; página 8: hay que sustituir
        LOAD CX, [040h]   ; página 2: vuelve del swap
        HLT
```

To watch it: **Load** program 5, type a key (in the *Type* cell or on the
on-screen keyboard), choose the *Policy* and press RUN (or STEP INSTR). The
**Byte trace** panel, below the disk (**Todo** view), marks each stage with
the place, the byte and the instruction where it happens:

| Stage | What really happens |
|---|---|
| 1. Keyboard queue | The key waits at the head of the queue (`E0h`, in I/O frame 7). |
| 2. IN | `En_KBD` puts the head on the data bus and the MDR loads it. |
| 3. Register | S1 of `IN` copies it into `AX`. |
| 4. STORE | With the MDR carrying the key, the MMU translates `040h` (page 2). |
| 5. RAM | The L1D is write-through with no write-allocate: the byte reaches the RAM cell. |
| 6. Dirty page | Page 2 is left with `D = 1`: **the swap still holds `00h` at `040h`**. |
| 7. Write-back | Page 2 leaves the RAM and its 32 bytes go back to the swap: now `040h` holds the key. |
| 8. Page-in | `LOAD CX, [040h]` brings page 2 back from the swap: `CX` = the key. |

Below them, **Held by** says who has the byte (registers, RAM cell, swap) and
**RAM / swap** compares both: red while they differ and green once the
write-back makes them equal. With *Animar datos*, each new stage is
highlighted for a moment in the panel and in its map cell (the queue, the
swap), and *Seguir la acción* takes the view there. Without animation the
same is recorded, without pauses: results and counters do not change.

**Calculation** (with `A`, `41h`, in the queue before RUN). The code fits in
page 0 (`000h`–`017h`): 24 instruction-byte fetches, 1 read and 7 writes,
**32 translations** and 170 micro-operations. The first seven faults fill
frames 0–6 with pages 0 and 2–7, and page 8 needs a victim:

- **FIFO** first evicts page 0 (clean) at `STORE [100h]`. The fetch of
  `LOAD CX` (`015h`) asks for it again, and then page 2 leaves, dirty:
  **that write-back takes the key to the swap**. The data access of `LOAD`
  brings page 2 into frame 2 in place of page 3, also dirty (`33h` to the
  swap).
- **LRU** keeps page 0, which every fetch uses, and evicts page 2 at the same
  `STORE [100h]` (`013h`); then `LOAD` evicts page 3.

| After LOAD | Faults | Evictions | Write-backs | Write-back of the key | At `HLT` |
|---|:---:|:---:|:---:|---|---|
| FIFO | 10 | 3 | 2 | At the fetch of `LOAD CX` (`015h`) | `AX = CX = 41h`, `BX = 33h`; swap `040h = 41h` and `060h = 33h`; in RAM 0, 2 and 4–8 (4–8 with `D = 1`) |
| LRU | 9 | 2 | 2 | At `STORE [100h]` (`013h`) | The same |

**Before the write-back the difference is visible.** After `STORE [040h]`
the RAM holds `41h` at `020h` (page 2, frame 1) and the swap holds `00h` at
`040h`. RESET or Power at that moment also send the page back to the swap
before clearing the RAM (stage 7, *RESET/Power*). A later `IN` with another
key starts a new trace, unless the traced key is in RAM waiting for its
write-back. With program 2 (echo), the panel follows each key up to `AX`:
`OUT` does not write to memory.

Section 42 of `Verificar.ps1` checks the stages and their instruction, the
panel, the counters with both policies, the same run with and without
animation (and split in two, as after PAUSE), a RESET pressed during RUN and
Power. Section 37 runs it with RUN.

### Program 6 · Cache paths (L1/L2/RAM) (#114)

From the catalog: *Programa 6 · Recorridos de la caché (L1/L2/RAM)*. It is a
finite trace with the cases the real geometry allows (one-line L1I and L1D,
four-line L2), without changing any policy.

```asm
vuelta: LOAD AX, [A]   ; RAM -> L2 -> L1D; luego L2 HIT
        LOAD BX, [B]   ; misma línea: L1D HIT
        STORE [B], AX  ; write-through: L1D, L2 y RAM
        LOAD DX, [C]   ; otra línea: L1D pasa a C
        STORE [B], DX  ; L1D MISS, L2 HIT: L2 y RAM
        INC CX
        CMP CX, 2
        JNZ vuelta     ; 2a vuelta: L1 MISS, L2 HIT
        STORE [D], DX  ; L2 MISS: solo la RAM
        JMP fin        ; salta a otra línea de código
        ORG 018h
fin:    LOAD AX, [C]   ; 018h saca a C de L2 y de L1D
        HLT
```

The code is in page 0 (frame 0: lines `00h`, `08h`, `10h` and `18h`). `A`
and `B` (`040h`–`041h`), `C` (`048h`) and `D` (`050h`) are in page 2, which
goes to frame 1: lines `20h`, `28h` and `30h`. To watch it: **Load**
program 6 and press RUN or STEP INSTR, with the **Cache path** panel under
L2.

**Reasoned trace.** There are 49 accesses: 37 fetches, 7 data reads and 5
writes. These are the 18 that are not an L1I hit; the other 31 are.

| # | Access | Result | Why |
|---:|---|---|---|
| 1 | `I 00h` | L1I MISS, L2 MISS → RAM into L2 line 0 | cold start |
| 3 | `D 20h` | L1D MISS, L2 MISS → RAM into line 1 | first `LOAD [A]` |
| 6 | `D 21h` | L1D HIT | `B` is in `A`'s line |
| 9 | `W 21h` | L1D HIT, L2 HIT → RAM | write-through: L1D, L2 and RAM |
| 12 | `D 28h` | L1D MISS, L2 MISS → RAM into line 2 | `C` is in another line: L1D switches to `C` |
| 13 | `I 08h` | L1I MISS, L2 MISS → RAM into line 3 | second code line; L2 is now full |
| 15 | `W 21h` | L1D MISS, L2 HIT → RAM | L1D holds `C`: L2 and RAM change, L1D does not |
| 21 | `I 00h` | L1I MISS, L2 HIT (line 0) | second pass: the code comes back from L2 |
| 23 | `D 20h` | L1D MISS, L2 HIT (line 1) | `A` comes back from L2; the RAM is not read |
| 26, 29 | `D 21h`, `W 21h` | L1D HIT; L1D and L2 HIT | as 6 and 9 |
| 32, 33, 35 | `D 28h`, `I 08h`, `W 21h` | L1 MISS, L2 HIT | L2 keeps serving the pass |
| 42 | `I 10h` | L1I MISS, L2 MISS → RAM; `00h` leaves (LRU) | the operand of `STORE [D]` is in another line |
| 43 | `W 30h` | L1D MISS, L2 MISS → RAM only | no write-allocate: the line is not loaded |
| 46 | `I 18h` | L1I MISS, L2 MISS → RAM; `28h` leaves, **from L1D too** | inclusion |
| 48 | `D 28h` | L1D MISS, L2 MISS → RAM; `08h` leaves | `C` has to be read from the RAM again |

**Why `C` leaves at access 46.** L1 hits do not go through L2 and do not
renew its LRU. In the second pass, after `C` is read (32), line `08h` (33)
and `A`'s line (35, the write) are used. After the loop, `10h` evicts `00h`,
the oldest, and `18h` evicts `28h`. That is `C`'s line, which was still in
L1D: through inclusion it leaves L1D too, and `LOAD AX, [C]` has to go back
to the RAM.

| After LOAD | Hits / misses | At `HLT` |
|---|---|---|
| L1I | 31 / 6 | `18h` |
| L1D | 4 / 8 | `28h` |
| L2 | 8 / 8 | `10h`, `20h`, `18h` and `28h` |
| RAM | 7 lines read (56 B) and 5 bytes written | `B` = `D` = `33h` |

Also: 264 micro-operations, 2 page faults (pages 0 and 2) and no page
eviction; `AX = BX = DX = 33h` and `CX = 2`. The cases that do not fit in
this program are in others:

- I/O does not go through the cache: `IN` and `OUT` use frame 7, which is
  not cached;
- the invalidation of a reused frame shows in program 5 with FIFO:
  `STORE [100h]` takes page 8 to frame 0, and its three code lines leave L2
  and L1I;
- editing a byte in the matrix invalidates its line.

Section 43 of `Verificar.ps1` checks the 49 accesses one by one, the panel,
the narration and the paths, and the final state. It also compares the run
with and without animation and tests the invalidations, RESET and Power.
Section 37 runs it with RUN.

### Program 7 · Demonstration of every component (#115)

From the catalog: *Programa 7 · Demostración de todos los componentes*. It
is a short pass, 13 instructions and 147 micro-operations, through every
block of the simulator. What does not fit in such a short program is in the
guided steps of the matrix.

```asm
espera: IN AX, [KBD]   ; 00h si la cola está vacía
        CMP AX, 0
        JZ espera      ; vacía: seguir esperando
        OUT [LCD], AX  ; eco de la 1a tecla
        IN BX, [KBD]   ; la 2a tecla (la sigue el Byte trace)
        OUT [LCD], BX
        MOV CX, AX
        ADD CX, BX     ; 41h + 42h = 83h: SF = 1, OF = 1
        STORE [SUMA], CX  ; página 2: fallo; solo RAM
        LOAD DX, [SUMA]   ; RAM -> L2 -> L1D
        STORE [TECLA], BX ; L1D HIT: write-through
        ADD DX, 7Dh    ; 83h + 7Dh = 00h: ZF = 1, CF = 1
        HLT
        ORG 040h       ; página 2
SUMA:   DB 0
TECLA:  DB 0
```

**How to watch it.**

1. **Load** program 7 and use the **Todo** view.
2. Type `AB`, in the *Type* cell or on the on-screen keyboard.
3. Press RUN with *Animar datos*, or STEP INSTR to go instruction by
   instruction. Without keys, the program waits in its loop.
4. At `HLT`, press **RESET**: page 2 goes back to the swap.
5. Press **Power** twice, type `CD` and press RUN: the program is still in
   the swap.

**Duration.** In the minimized test Excel, RUN without animation took about
29 s (196 ms per micro-operation), and with *Animar datos* at speed 10
about 2 minutes (115 s). A visible window is slower, because Excel
repaints the map; that measurement has not been made yet.

**Coverage matrix.** Section 44 of `Verificar.ps1` checks program 7; the
guided steps are checked by their programs' sections. Each piece of
evidence is a value or a counter the CPU leaves, not a color.

| Component | Step | What you see | Expected result | Evidence |
|---|---|---|---|---|
| Catalog and LOAD | **Load** program 7 | the program in the editor and in swap pages 0 and 2 | 21 bytes: 19 of code at `000h`–`012h` and 2 of data at `040h`–`041h` | §44 |
| Keyboard and its queue | `AB`; `IN AX` and `IN BX` | the `E0h`–`E7h` queue, `En_KBD`, the MDR | `AX = 41h`, `BX = 42h`; empty queue (`H=2 T=2 N=0`) | §44 |
| LCD | `OUT [LCD], AX` and `OUT [LCD], BX` | `Ld_LCD` and the `E8h`–`EFh` buffer | the LCD shows `AB` | §44 |
| ALU and flags | `ADD CX, BX` and `ADD DX, 7Dh` | Operand 1 and 2, Operation and the flags | `CX = 83h` with SF = OF = 1; `DX = 00h` with ZF = CF = 1 | §44 |
| Registers and internal bus | `MOV`, each instruction's XFERs | the AX–DX, TMP1 and TMP2 chips | `AX = 41h`, `BX = 42h`, `CX = 83h`, `DX = 00h` | §44 |
| Control word, buses and tri-state | every micro-operation | *Control word*, the buses and the buffers | 147 steps: the derived word matches the buses, one driver per bus and 0 violations | §44 |
| MMU and page faults | the first fetch and `STORE [SUMA]` | the MMU panel and the frame table | 22 translations; 2 faults (pages 0 and 2 to frames 0 and 1), no evictions | §44 |
| Caches | fetches, `LOAD` and `STORE` | L1I, L1D, L2 and *Cache path* | L1I 16/3, L1D 1/2, L2 1/5; `STORE [TECLA]` with an L1D HIT and write-through | §44 |
| Byte trace | `IN BX`, then `STORE [TECLA], BX` | stages 1 to 6: the key in RAM, the swap still `00h` | stage 6, `42h` at `021h` | §44 |
| Swap and write-back | RESET after `HLT` | the swap at `040h`–`041h` | `83 42` in the swap; stage 7 *RESET/Power* | §44 |
| Power | Power twice, `CD` and RUN | a cold start with the program in the swap | `AX = 43h`, `BX = 44h`, `CX = 87h`, `DX = 04h` with CF = 1; LCD `CD` | §44 |
| Animation | RUN with and without *Animar datos* | the #113 and #114 paths | the same accesses and the same state | §44 |
| Replacement and write-back on eviction | programs 4 and 5 | FIFO and LRU, the swap | their tables, above | §41, §42 |
| L2 reuse, LRU and inclusion | program 6 | *Cache path* | its trace, above | §43 |
| Page faults and cache from the assignment | program 3 | FIFO and LRU | its table, above | §30 |
| C/C++ | C++ sheet: *Aritmética: a + b - c*, **Compilar y cargar** and RUN | **Variables** | `a = 200`, `b = 100`, `c = 50`, `r = 4` | §40, §44 |

**Calculation** (with `AB`). There are 19 instruction-byte fetches, 1 read
and 2 writes: 22 translations. Code lines `00h`, `08h` and `10h` miss in L1I
and L2 and come from RAM. `STORE [SUMA]` misses in L1D and L2 and, with no
write-allocate, only writes RAM. `LOAD DX, [SUMA]` brings line `20h` into L2
and L1D, which is why `STORE [TECLA]` hits in L1D and L2. Total: L1I 16/3,
L1D 1/2, L2 1/5, and RAM, 4 lines read and 2 bytes written.

Section 44 checks every row for program 7: the state halfway and at the
end, the 22 cache accesses, the control word and tri-state over the 147
steps, RESET, Power, the C/C++ step and that everything ends the same with
and without animation. Section 37 runs it with RUN.

---

## 12. System console

Next to the keyboard and the LCD there is a black console with 19 visible
lines and a 400-line history. The command is typed after the `>` and runs
with **Enter** or **Send**. Colors: **green** for the command and success,
**cyan** for information, **amber** for warnings and **red** for errors.

Every command calls the same routine as its button or panel (STEP, RUN,
RESET, the catalog, the keyboard queue) and says what it did and where to
look. The LCD remains the output of programs.

| Command | Alias | Arguments | What it does |
|---|---|---|---|
| `AYUDA` | `HELP` | | lists the commands |
| `LIMPIAR` | `CLEAR` | | clears the console |
| `ESTADO` | `STATUS` | | CPU and program state |
| `CATALOGO` | `CATALOG` | | disk programs: `[n]` and the chosen one with `*` |
| `ABRIR` | `OPEN` | `n` | opens program `n` (or by name) in the editor |
| `VERIFICAR` | `VERIFY` | | assembles the editor without loading it |
| `CARGAR` | `LOAD` | | loads the chosen program into the virtual pages |
| `PASO` | `STEP` | `[n]` | `n` micro-operations (STEP) |
| `INSTR` | `INSTR` | | one whole instruction (STEP INSTR) |
| `EJECUTAR` | `RUN` | | the program until `HLT` or PAUSE (RUN) |
| `PAUSA` | `PAUSE` | | stops a running RUN |
| `RESET` | `RESET` | | registers and PC to zero (RESET) |
| `REG` | `REGS` | | registers and flags |
| `MEM` | `MEM` | `addr [n]` | `n` bytes from virtual address `addr` |
| `PAGINAS` | `PAGES` | | pages in RAM, frames and MMU counters |
| `CACHE` | `CACHE` | | lines and counters of L1I, L1D and L2 |
| `TECLA` | `KEY` | `text` | types the text into the keyboard queue (8 B) |

`TECLA abc` leaves `61 62 63` at `E0h`–`E2h`; anything that does not fit in
the queue, or is not printable ASCII, is shown in red with the reason.

---

## 13. Build and test

Requirements: Excel for Windows with *Trust access to the VBA project object
model* enabled (Options → Trust Center → Macro Settings). Close the `.xlsm`
before regenerating it.

```powershell
powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1
powershell -ExecutionPolicy Bypass -File build\Verificar.ps1
powershell -ExecutionPolicy Bypass -File build\Exportar-Doc.ps1
```

- `Generar-Simulador.ps1` builds the workbook from `vba/` and `build/`.
- `Verificar.ps1` groups the tests into numbered sections: ALU and flags,
  assembler, examples, virtual memory, MMU, page faults, caches, buses,
  control word, I/O, catalog, programs 1–3, console, matrix formats and the
  Teoria sheet, among others. If any test fails, it exits with code 1. With
  `-Secciones "9,28-30"` it runs only those sections; if you ask for 8, 20
  or 25, it adds 3, 19 or 23, which they depend on. At the end it summarizes,
  per section, passed and failed checks, seconds and memory: the system's
  committed memory, Excel's private memory and its shared GPU memory, which
  also comes out of RAM with integrated graphics.
- `Exportar-Doc.ps1` regenerates, from the workbook, the ISA table, the
  example 1 trace, the control-word specification and its activation
  equations: in Spanish in `README.md` and in English in `README_EN.md`.
- `Comprobar-Docs.ps1` checks, without Excel, that the Spanish and English
  documents match: the same numbered sections, the generated blocks, the
  relative links and their anchors, English documents linking to English
  documents, no Spanish terms in the English generated tables, and that each
  image in `docs/img` exists, weighs 250 KB or less, has alt text and is used
  in both languages. It also requires the same Mermaid diagrams in both
  languages, and at least 7 in each README.
- `Capturas-Manual.ps1` regenerates with one command the workbook screenshots
  that illustrate this README and the manuals (`docs/img`). The installation
  ones are taken by hand in Windows.
- `Comprobar-Capsulas.ps1` checks the records in `capsulas/` and, for the
  ready capsules, the length, the titles and the ES/EN subtitle tracks
  ([capsule format](capsulas/README.md)).
- `Comprobar-Sitio.ps1` assembles the portal as it is published and checks
  its pages, the texts in both languages and its links.
- `Comprobar-Layout.ps1` checks the map geometry without opening Excel.
- `Comprobar-Vba.ps1` checks the VBA without opening Excel: ASCII only,
  `Option Explicit`, module-level declarations before the first procedure
  and that every identifier is always spelled the same way. VBA unifies
  letter case across the whole project; if `vba/` spells a name two ways, the
  workbook no longer matches `vba/`.

**Continuous integration.** GitHub Actions runs four workflows, none of
them with Excel:

| Workflow | When | What it checks |
|---|---|---|
| `comprobaciones.yml` | Every push and pull request | On Windows, the syntax of the `build/` scripts, the map geometry, the palette and the VBA; on Linux, the documentation (`Comprobar-Docs.ps1`) |
| `capsulas.yml` | Changes in `capsulas/` | The 8 records and the tracks of the ready capsules, plus a self-test with broken cases |
| `cuantica.yml` | Changes in `cuantica/` | Python 3.12 with pinned versions: the pytest tests, a negative control (without the CNOT the tests fail) and `bell.py`, whose circuit and histogram are kept as an artifact |
| `sitio.yml` | Every pull request and every push to `develop` | The assembled portal, its ES/EN texts and its links, with its self-test; a push to `develop` publishes it on GitHub Pages |

The Excel test battery runs locally, because GitHub runners have no Office:
a task only needs its own sections, and the full battery is kept for the end
of each batch or release.

### Workbook integration rule

`SimuladorCPU8bits.xlsm` is a **generated binary** file: it is built from
`vba/` and `build/`, and Git cannot merge two different versions of it.

1. **`feature/` and `bugfix/` branches carry sources and brand assets** (`vba/`,
   `build/`, `docs/`, `assets/branding/` and the READMEs), never the `.xlsm`.
   Required brand assets are versioned; `imgs/` stays local and ignored.
2. **To view or test a branch, generate a preview outside the repository**,
   which is not versioned:

   ```powershell
   powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1 -Salida "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   powershell -ExecutionPolicy Bypass -File build\Verificar.ps1 -Libro "$env:TEMP\SimuladorCPU8bits-preview.xlsm"
   ```

3. **Only the integrator regenerates the repository's workbook**, Leonardo
   ([@Duranzzz](https://github.com/Duranzzz)), when preparing each release:
   he opens `release/<version>` from `develop`, generates the workbook and
   verifies it. The workbook is committed only if `Verificar.ps1` finishes
   without failures, and the `release` branch is merged into `main` and back
   into `develop` through PRs.
4. **A conflict on the `.xlsm` is never solved by picking one copy**: the
   workbook is regenerated from the merged sources.

### Repository layout

```
SimuladorCPU8bits.xlsm     The simulator (generated workbook; see the integration rule)
README.md · README_EN.md   This documentation, in Spanish and English
LICENSE · NOTICE.md        MIT license and what it does not cover: marks, logo and photos
docs/MANUAL.md             User manual (Spanish)
docs/MANUAL_EN.md          User manual (English)
docs/img/                  Screenshots of the README and manuals (Capturas-Manual.ps1)
docs/cuantica/             Quantum theory and hardware chapters (ES/EN)
docs/AUDITORIA-PARCIAL2.md Audit of the Second Partial release
docs/Defensa-Final.html    Final defense slides (ES/EN, offline)
docs/*-P2.*                Second Partial document and defense (history)
cuantica/                  Bell state with Qiskit: bell.py, tests and results
capsulas/                  Records, scripts and subtitles of the 16 capsules
site/                      GitHub Pages portal: pages, styles, scripts and ES/EN texts
assets/branding/           Team and UCB logos with provenance
imgs/                      Local images/evidence, ignored by Git
.github/workflows/         Checks, capsules, quantum and portal on GitHub Actions
build/
├── Layout.ps1             System map: zones, panels, views and wiring
├── Generar-Simulador.ps1  Builds the whole workbook
├── Verificar.ps1          Tests, by section
├── Exportar-Doc.ps1       Regenerates the ISA table, trace, control word and its equations in the READMEs
├── Comprobar-Layout.ps1   Map geometry, without Excel
├── Comprobar-Paleta.ps1   Palette against the logo, and contrast
├── Comprobar-Docs.ps1     Spanish/English documentation parity, without Excel
├── Comprobar-Capsulas.ps1 Capsule records and subtitles, without Excel
├── Comprobar-Sitio.ps1    Assembled portal: pages, ES/EN texts and links
├── Comprobar-Vba.ps1      VBA without Excel: ASCII, declarations and letter case
├── Captura.ps1            PNG image of a sheet or range
├── Capturas-Manual.ps1    The docs/img screenshots, with one command
├── Emitir-Svg.ps1         SVG preview of the map
├── Probar-Vba.ps1         Reloads only the VBA into a generated workbook
├── Diagnosticar-Vba.ps1   Finds the module that breaks compilation
├── Pdf-A-Png.ps1          Rasterizes a PDF (used by Captura.ps1 and Capturas-Manual.ps1)
└── Comun.ps1              Dedicated Excel instance and utilities
vba/
├── ModISA.bas             Instruction table (decoding ROM)
├── ModCPU.bas             Registers, flags and ALU
├── ModSecuenciador.bas    Control Unit: microprograms and log
├── ModControl.bas         Control word and bus rules
├── ModBus.bas             External bus and tri-state buffers
├── ModAcceso.bas          Access interface: MMU, cache and RAM
├── ModVirtual.bas         Swap, frame table, MMU and page faults
├── ModCache.bas           L1I, L1D and L2 caches, their panels and paths
├── ModMemoria.bas         RAM in 8 frames: matrix, formats and inspector
├── ModES.bas              Keyboard and LCD
├── ModEnsamblador.bas     Two-pass assembler
├── ModCSubset.bas         Didactic C/C++ subset (C++ sheet)
├── ModCatalogo.bas        Disk program catalog
├── ModConsola.bas         System console
├── ModEditor.bas          Editor colors
├── ModAnimacion.bas       Buses, travelling data and speed
├── ModRecorrido.bas       Trace of the IN key up to the swap
├── ModVista.bas           Map views and follow-the-action
├── ModInterfaz.bas        Buttons, Teoria sheet and test API
├── ModUtil.bas            Formats and text
├── HojaSimulador.cls.txt  Sheet events
└── ThisWorkbook.cls.txt   Workbook events
```

---

## 14. Project management

**Kanban.** The Final tasks live on the public
[Project 9](https://github.com/users/Duranzzz/projects/9) in GitHub Projects,
with the columns *Backlog*, *To Do*, *In Progress*,
*In Review / Testing* and *Done*. Each task is an issue with a description,
objective, acceptance criteria, tests, owner, priority, estimate and
milestone.

**Gitflow.**

```mermaid
gitGraph
    commit id: "First Partial"
    branch develop
    checkout develop
    branch feature/user/topic
    checkout feature/user/topic
    commit id: "task"
    checkout develop
    merge feature/user/topic id: "Reviewer assigned"
    branch release/version
    checkout release/version
    commit id: "generated and verified workbook"
    checkout main
    merge release/version id: "delivery"
    checkout develop
    merge release/version id: "merge-back"
```

- `main` holds the deliveries and `develop` integrates the work.
- Each task is developed on its own branch, `feature/<user>/<topic>` or, for
  fixes, `bugfix/<user>/<topic>`, and returns to `develop` through a pull
  request.
- Each pull request links to the relevant GitHub issue and has an assigned
  reviewer. The review and its outcome are recorded in the pull request
  history. During the Second Partial, approvals were recorded by delegation.
  The assignment identifies the team member responsible for the review.
- **In the Final**, each pull request is opened from its owner's account,
  approved from the account of the assigned reviewer, who is another member,
  and merged into `develop` by Leonardo. Each card moves across the board in
  order: *Backlog*, *To Do*, *In Progress*, *In Review / Testing* and *Done*,
  and only reaches *Done* with the evidence of its tests.
- Each card carries its closing test. The Excel test battery, the checks
  without Excel and the continuous-integration workflows are the evidence
  each pull request cites.
- Each release is prepared on `release/<version>`, the only branch where the
  workbook is regenerated.
- Commits follow the `type(scope): description` format (`feat`, `fix`,
  `docs`, `test`, `chore`…) and reference their issue.

---

## 15. Design decisions

- **The course slides and example as the reference.** The CPU layout and
  the explanation of the instruction cycle follow the course slides and the
  class example. The bibliography of the class material cites *Informática
  básica*. [Section 17](#17-bibliography) adds further reading on the
  datapath, control and the memory hierarchy.
- **The class slide as the base, English names.** The diagram follows the
  layout of the class slide, but components use their English technical
  names (`MAR`, `MDR`, `Decoder`, `Sequencer`…); the table in
  [section 4](#4-architecture) and the Teoria sheet give the equivalence. On
  the slide RDM is the **address** register and RIM the **data** register;
  the video's audio swaps them at one point, and here the slide is
  followed, consistent with `RDM ← C.P.` and `RIM ← M(RDM)`.
- **Internal data bus.** With four general-purpose registers, the ALU and
  the MDR, point-to-point buses became a tangle; a shared bus is also the
  model of the 8085/8086 diagrams in the slides.
- **The PC is incremented in the ALU**, as on the slide, in two cycles and
  without touching the flags. Example 1 takes 470 cycles (408 with a
  dedicated incrementer).
- **The operand is fetched in DECODE** ("prepare the operands"), like the
  8085's operand read cycles.
- **`HLT = 00h`**: an empty area halts the CPU.
- **x86 flag semantics**, because the assignment asks for an "8-bit x86".
- **Caches behind the MMU** (physical addresses): two virtual pages never
  share a line by mistake.
- **State in hidden sheets**, not in VBA variables: it survives a reset of
  the VBA project.
- **A large, flat map.** The sheet is a big map explored with views and
  zoom, without frozen panes; text that must be read is read in the detail
  views or by zooming in.

---

## 16. Team identity

**«En mi compu sí le daba»** ("It worked on my machine"): Leonardo
(`Duranzzz`), Luna (`Luugallego17`) and Belén (`belenmejia07`).

- **Name:** always written exactly like this, with the accent on «sí»;
  inside a sentence it goes between Spanish quotation marks (« »).
- **Logo:** [`assets/branding/team-logo.jpeg`](assets/branding/team-logo.jpeg), a chip with an 8 × 8 bit
  matrix, a green check mark and the memory cursor in amber. It is used
  whole and on its own dark background, without cropping, distorting or
  recoloring it, with clear space of at least 10 % of its width, and at
  2.5 cm (about 100 px) wide or more.

### Palette

Colors taken from the logo. `build/Comprobar-Paleta.ps1` compares them with
its pixels and measures their contrast.

| Color | Hex | In the logo | Role |
|---|---|---|---|
| Background | `#0E1B14` | Background | Header band, covers and dark title areas; text on light backgrounds |
| Green | `#2DA865` | Check mark and «SÍ LE DABA» | Accent: keywords, correct state, buttons |
| Amber | `#E1A744` | Memory cursor | Spot highlight: what is selected or has just changed |
| Cream | `#EDEBDE` | «EN MI COMPU» | Main text on dark; alternative light background |
| Grey | `#BCBEB1` | Chip pins | Secondary text on dark |
| Grid | `#233029` | — | Lines, separators and panels on dark; never text |

### Where it applies

| Piece | How |
|---|---|
| *Simulador* sheet | Header band on the background color, with the logo and the name in cream. The map, matrix, editor and log stay light |
| README | This section: name, logo and palette |
| Document | Dark cover with the logo; light body, with green accents at 18 pt or larger |
| Slides | Light theme; cover and section dividers with the dark band |

### Usage rules

1. **Projector readability:** the simulation area stays light; the dark
   palette is limited to the header band and title areas.
2. **On a dark background**, text is cream, secondary text grey, and green
   and amber are used for emphasis.
3. **On a light background**, text is `#0E1B14`; green only for large text
   (18 pt, or 14 pt bold) on white; amber and grey never as text on light.
4. **On a green, amber or grey fill**, text is `#0E1B14`.
5. **Green and amber have little contrast with each other** (1.42:1) and are
   confused by some kinds of color blindness: a state is never told apart by
   that pair of colors alone.
6. **The palette does not replace the simulator's functional colors**
   (buses, active path, changing register), which follow the map legend.

### Measured contrast (WCAG 2.x)

Minimums: 4.5:1 for normal text and 3:1 for large text.

| Text | Background | Contrast | Level | Allowed use |
|---|---|:---:|:---:|---|
| Cream | Background | 14.79:1 | AAA | Normal text |
| Grey | Background | 9.40:1 | AAA | Normal text |
| Green | Background | 5.82:1 | AA | Normal text |
| Amber | Background | 8.28:1 | AAA | Normal text |
| Cream | Grid | 11.49:1 | AAA | Normal text |
| Grey | Grid | 7.30:1 | AAA | Normal text |
| Green | Grid | 4.52:1 | AA | Normal text |
| Amber | Grid | 6.43:1 | AA | Normal text |
| Background | White | 17.71:1 | AAA | Normal text |
| Background | Cream | 14.79:1 | AAA | Normal text |
| Background | Green | 5.82:1 | AA | Normal text |
| Background | Amber | 8.28:1 | AAA | Normal text |
| Background | Grey | 9.40:1 | AAA | Normal text |
| Green | White | 3.04:1 | AA large | Large text only |

Not used as text: green on cream (2.54:1), amber on white (2.14:1), amber on
cream (1.79:1), grey on white (1.89:1), grey on cream (1.57:1), cream on
green (2.54:1), white on green (3.04:1), cream on amber (1.79:1) and grid on
background (1.29:1).

---

## 17. Bibliography

Course material, on which the CPU layout and the explanation of the
instruction cycle are based:

- Alcalde Lancharro, E., & García López, M. *Informática básica*. McGraw-Hill.
  It is the bibliography cited by the class material (the «Bibliografía»
  slide in J. Filippi's video), which does not state the edition. The
  [REBIUN catalogue](https://catalogo.rebiun.org/OpacDiscovery/public/catalog/detail/pdf?detailId=b2FpOmNlbGVicmF0aW9uOmVzLmJhcmF0ei5yZW4vMjk2MDA4OQ)
  records the 2nd edition, from 1994 (ISBN 8448118510).
- Filippi, J. (2020, June 15). *2 Estructura de un computador Ciclo de
  Instrucción Ej1* [Video]. YouTube. https://www.youtube.com/watch?v=q4MAxVeNny4
- Course slides: *Ciclos del CPU*, *Hitos y Registros* and *Componentes*.

### Further reading

Reference texts consulted at this stage as theoretical background; the
Second Partial design followed the course material.

- Patterson, D. A., & Hennessy, J. L. *Computer Organization and Design
  RISC-V Edition: The Hardware/Software Interface* (2nd ed.). Morgan
  Kaufmann. ISBN 9780128203316. Processor, control and memory hierarchy
  (chapters 4 and 5, appendix C).
  [Elsevier page](https://shop.elsevier.com/books/computer-organization-and-design-risc-v-edition/patterson/978-0-12-820331-6).
- Stallings, W. *Computer Organization and Architecture: Designing for
  Performance* (11th ed.). Pearson, 2019. ISBN 9780134997193. Buses, cache
  and memory.
  [Pearson page](https://www.pearson.com/en-us/subject-catalog/p/computer-organization-and-architecture/P200000003394/9780134997193).
- Harris, D. M., & Harris, S. L. *Digital Design and Computer Architecture*
  (2nd ed.). Morgan Kaufmann. ISBN 9780123944245. Sequential logic,
  multicycle microarchitecture, cache and virtual memory (chapters 3, 7 and
  8).
  [Elsevier page](https://shop.elsevier.com/books/digital-design-and-computer-architecture/harris/978-0-12-394424-5).
