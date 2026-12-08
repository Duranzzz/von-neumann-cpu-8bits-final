# User manual — 8-bit CPU Simulator

[Español](MANUAL.md) · **English**

A practical guide to the `SimuladorCPU8bits.xlsm` workbook: what is on the
sheet, where the code goes, what each control does and how to read each
panel. The architecture (buses, control word, virtual memory, caches, ISA)
is explained in the [README](../README_EN.md). The [project portal](https://duranzzz.github.io/von-neumann-cpu-8bits-final/)
brings together this manual, the download, the videos and the quantum
module, in Spanish and English.

On-screen labels are quoted as they appear in the workbook: the map uses
English names (`MAR`, `Sequencer`, `Cache hierarchy`…), while some controls,
messages and the narration are in Spanish. Their meaning is given in
parentheses.

## Contents

1. [Opening the simulator](#1-opening-the-simulator)
2. [Sheet map](#2-sheet-map)
3. [Navigating and reading](#3-navigating-and-reading)
4. [Writing a program](#4-writing-a-program)
5. [Execution controls](#5-execution-controls)
6. [Program catalog](#6-program-catalog)
7. [What you see while it runs](#7-what-you-see-while-it-runs)
8. [Virtual memory: MMU, frame table and policy](#8-virtual-memory-mmu-frame-table-and-policy)
9. [Cache panels](#9-cache-panels)
10. [RAM matrix and inspector](#10-ram-matrix-and-inspector)
11. [Keyboard, queue and LCD](#11-keyboard-queue-and-lcd)
12. [System console](#12-system-console)
13. [Error messages](#13-error-messages)
14. [Quick recipes](#14-quick-recipes)
15. [Demonstration script](#15-demonstration-script)

---

## 1. Opening the simulator

1. Download **SimuladorCPU8bits.xlsm** from the
   [direct link](https://github.com/Duranzzz/von-neumann-cpu-8bits-final/releases/latest/download/SimuladorCPU8bits.xlsm),
   which always points to the latest release. Before opening it, right-click
   the file, open **Properties**, tick **Unblock** and click **OK**.

   ![Windows file properties with the Unblock checkbox selected](img/instalacion-1-desbloquear.png)

   If Excel shows the red *Security Risk* banner, close the workbook
   and repeat the unblock step.

   ![Red Excel Security Risk banner explaining that macros are blocked](img/instalacion-2-riesgo.png)
2. Open it with **Excel for Windows desktop**. If *Protected View*
   appears, click **Enable Editing**.

   ![Excel Protected View banner with the Enable Editing button](img/instalacion-3-vista-protegida.png)

   Click **Enable Content** on the yellow bar. The map is visible with
   macros disabled and the buttons remain inactive. Excel for the web
   does not run VBA.

   ![Yellow Excel warning with the Enable Content button](img/instalacion-4-habilitar-contenido.png)
3. Work on the **Simulador** sheet. The **Log** sheet (the full
   micro-operation trace) and the **Teoria** sheet (theory summary and ISA
   table) are for reference. The **C++ (subconjunto)** sheet translates a
   C/C++ subset into assembly (section 4).
4. When opened, the simulator is **powered on** (green **Power** button) and
   the CPU is in its **initial state**: registers at zero, empty log and the
   selected program already loaded.
5. When closing, it **does not ask to save**: what happened during the run
   is not kept. To keep a program of your own, use the catalog's **Save**
   (section 6), which also saves the workbook, or **Ctrl+S**.

---

## 2. Sheet map

The **Simulador** sheet is a large, flat map with no frozen panes.

| Zone | Where | What it contains |
|---|---|---|
| **Identity band** | Row 1, full width | Logo, team name, members and project. |
| **Controls** | Top left | **Power** (next to the title), execution buttons, *Velocidad* (speed), *Animar datos* (animate data), the instruction and cycle counter, the view buttons and *Seguir la acción* (follow the action). |
| **Editor** | Below the controls | The assembly program and, below it, the status messages. |
| **Disk** | Left column of the map | *Program:* with its **Load**, the program **catalog** and the **swap area** (16 pages). |
| **Virtual memory (MMU)** | Right of the disk | The **frame table**, the **MMU · VA → PA** panel and the replacement **policy** (*Policy*). |
| **CPU** | Top centre | *Microprogram* list, Control Unit (Clock, Decoder, Sequencer, phases and **Control word**), ALU with TMP1/TMP2, Op 1/Op 2 and Flags, registers AX–DX, PC, IR, MAR and MDR, the internal data bus and the tri-state indicators. |
| **Trace** | Top right | The micro-operation **log**, the **narration** panel and the map **legend**. |
| **External bus** | Middle band | Virtual address, address, data and control lanes, each with its value. |
| **RAM** | Bottom left | The 256-byte **matrix** (8 frames of 32 B) and the cell **inspector**. |
| **Caches** | Bottom centre | The **L1I**, **L1D** and **L2** panels and the traffic with the RAM. |
| **Input / Output** | Bottom right | **Keyboard** (8-byte queue), **LCD 8×1**, **system console** and, below them, the **on-screen keyboard**. |

![The whole Simulador sheet with example 1 halfway through: the team band, the controls with the editor, the disk, the MMU, the CPU and the trace at the top; the external bus in the middle; RAM, caches and input/output at the bottom](img/vista-todo.png)

---

## 3. Navigating and reading

The **Todo** (all), **CPU**, **Memoria** (memory), **Disco** (disk), **E/S**
(I/O) and **Demo** buttons, under the controls, set the zoom and scroll to
each zone. The zoom is computed from the size of the Excel window, so it
changes from one computer to another.

| View | What it frames | Observed zoom* |
|---|---|:---:|
| **Todo** | The whole map, for orientation | 35 % |
| **CPU** | The CPU and the trace (log, narration and legend) | 65 % |
| **Memoria** | **Only the RAM matrix**, to read its bytes | 130 % |
| **Disco** | Catalog, swap, frame table and MMU | 51 % |
| **E/S** | Keyboard, LCD, console and on-screen keyboard | 65 % |
| **Demo** | **The Control Unit and the log, side by side**, to follow each STEP | 121 % |

\* On a 1360×768 monitor with Excel maximized and the ribbon shown. Other
screens give other zooms: the Memoria and Demo views bring their content as
close as it fits (up to Excel's 400 %) and the other views stay below 100 %.

![CPU view with example 1 at micro-operation D5: the Microprogram list, the Control Unit with the FAULT lamp off, the ALU, the registers, the internal bus and, on the right, the log and the narration](img/vista-cpu.png)

![Disco view: the chosen program with its Load, the catalog, the swap area with its 16 pages, the frame table and the MMU panel](img/vista-disco.png)

### Recommended view for the demonstration: Demo

To explain the instruction cycle with **STEP**, use the **Demo** view. It
splits the window into two panes that share the rows:

- **On the left, the Control Unit:** the clock (*Clock*, `T n`), the
  *Sequencer* with the phase, the *Decoder*, the IR, the PC and the **Control
  word** panel with its 32 signals and the word in hexadecimal, binary and
  vertical form.
- **On the right, the log:** its last 18 lines, with the most recent one on
  top and highlighted.
- **Above the Control Unit:** the **STEP**, **STEP INSTR** and **Vista CPU**
  (CPU view) buttons. They are the usual controls, so you do not need to
  leave the view.

![Demo view: on the left the Control Unit with the clock at T 23, the Decoder, the IR, the PC and the control word; on the right the log, with the latest micro-operation on top](img/vista-demo.png)

On 1360×768, with Excel maximized and the ribbon shown, it opened at
**121 %**. At that zoom the hexadecimal word reads at about 8 pt, the signals
at about 7 pt and the log at about 10 pt, with no scrolling and no sheet
change. On each STEP, the clock (`T 5`), the top log line (`[0005] FETCH F5
…`) and the lit signals belong to the same micro-step.

To show the **registers and buses**, press **Vista CPU** (above the Control
Unit or among the controls): it removes the split and frames the whole CPU
again. *Seguir la acción* does not move the panes of the Demo view.

- In the **Memoria** view, at that 130 %, hexadecimal and decimal read at
  about 12 pt. **Binary** and **mnemonic** use two lines inside each cell and
  show at about **6 pt**: small but readable. Zoom in a little more with
  Excel's zoom if needed.
- The map **legend** (8 pt) is in the trace zone and the log title is
  10.5 pt; they read well in the **CPU** view or by zooming in.
- With **Seguir la acción** (follow the action) ticked, the map scrolls by
  itself to the route that lights up, without changing the zoom. It starts
  unticked.
- To read a small panel, Excel's own zoom also works (Ctrl + mouse wheel):
  the sheet has no frozen panes. The Demo view splits the window, and any
  other view makes it whole again.

---

## 4. Writing a program

Code goes **only in the editor's `Código` (code) column**: the 40 cells
**`C13:C52`**, under the *Programa en ensamblador* (assembly program) title
and the *Dir · Código · Bytes* header.

```
        B      C                          D
  11    Programa en ensamblador
  12    Dir    Código                     Bytes
  13    000    MOV AX, 5                  10 05     <- write here
  14    002    HLT                        00        <- and here
  ...
  52
  53    (status messages: errors and confirmations)
```

- **`Dir`** (address) and **`Bytes`** are not typed by hand: **LOAD** fills
  them with the virtual address of each line and its machine code.
- **One instruction per line.** Blank lines are allowed. If a line is very
  long, Excel shrinks it to fit; it still assembles.
- The apostrophe shown in the formula bar (`'MOV AX, 0`) is not part of the
  program: it is Excel's "this is text" mark. You do not need to type it.
- For a quick start, pick a program from the catalog (section 6).

### Line format

```
[label:]  instruction  [operand[, operand]]   [; comment]
```

| Element | Rule | Example |
|---|---|---|
| Label | letters, digits and `_`; ends with `:`; case-insensitive | `bucle:` |
| Register | `AX`, `BX`, `CX` or `DX` | `ADD CX, DX` |
| Immediate | a one-byte number | `MOV AX, 5` |
| Memory | in brackets, from `000h` to `1FFh` | `LOAD AX, [80h]` · `STORE [1A0h], BX` · `LOAD CX, [NUM1]` |
| Indirect through BX | `[BX]`: the address is the value of BX (`000h`–`0FFh`); BX only | `LOAD DX, [BX]` · `STORE [BX], AX` |
| Jump target | label or address, **without** brackets, in `000h`–`0FFh` | `JNZ bucle` |
| I/O ports | `[KBD]` and `[LCD]` | `IN AX, [KBD]` · `OUT [LCD], AX` |
| Comment | from `;` to the end of the line | `; product = 0` |

**Numbers:** `12` decimal · `0Ch` or `0x0C` hexadecimal · `1010b` binary ·
`-1` negative (stored as `FFh`, two's complement). Immediates and `DB` data
fit in one byte: 0–255, or −128 to 127 signed.

**Addresses:** they are virtual, 9 bits wide. Data can go in `000h`–`1FFh`;
instructions and jump targets in `000h`–`0FFh`, because the PC is 8 bits
wide. Each virtual address has its own byte: `0A0h` and `1A0h` are
different data.

**Directives:** `ORG n` continues assembling at address `n` (up to `1FFh`);
`DB a, b, …` reserves bytes with those values (`NUM1: DB 5`).

**x86 aliases:** `MOV reg, [addr]` = `LOAD`, `MOV [addr], reg` = `STORE`
(also with `[BX]`), `JE` = `JZ`, `JNE` = `JNZ`. There are no 32-bit
registers, indexed addressing with a displacement, `MUL`, `DIV`, `PUSH`,
`POP`, `CALL` or `RET`: multiplication is a loop of additions (catalog
program 1).

**Indirect through BX:** `LOAD reg, [BX]` reads the cell whose address is
BX, and `STORE [BX], reg` writes to it. They take 1 byte (`C0h`–`C3h` and
`C8h`–`CBh`), and the A8 bit is 0, so they reach `000h`–`0FFh`. With STEP
you see `E1 MAR ← BX`: the `BX → MAR` wire lights up and the control word
carries `En_BX` and `Ld_MAR`. `[AX]`, `[CX]` and `[DX]` are errors: only BX
can be the base. To walk through an array, increment BX in a loop (catalog
example 4).

### Instructions

| Group | Instructions | Notes |
|---|---|---|
| Transfer | `MOV AX, 5` · `MOV DX, CX` | No flags changed. |
| Memory | `LOAD CX, [80h]` · `STORE [1A0h], AX` | Addresses `000h`–`1FFh`; no flags changed. |
| Indirect memory | `LOAD DX, [BX]` · `STORE [BX], AX` | 1 byte; the address is BX (`000h`–`0FFh`); no flags changed. |
| Arithmetic | `ADD` · `SUB` · `INC CX` · `DEC DX` | Update `ZF CF SF OF`; `INC` and `DEC` leave `CF`. |
| Logic | `AND` · `OR` · `XOR` · `NOT AX` | Set `CF = OF = 0`; `NOT` leaves the flags. |
| Compare | `CMP CX, 5` | Subtracts without storing: only the flags remain. |
| Jumps | `JMP` · `JZ`/`JE` · `JNZ`/`JNE` · `JC` · `JNC` · `JS` · `JNS` | Target: label or address. |
| I/O | `IN reg, [KBD]` · `OUT [LCD], reg` | 1 byte; no flags changed. `IN` returns `00h` when the queue is empty. |
| Control | `HLT` · `NOP` | `HLT` stops the clock. |

Two-operand operations take a register and an immediate (`ADD CX, 5`) or two
different registers (`SUB DX, BX`); a register with itself (`MOV CX, CX`)
does not exist. `INC`, `DEC` and `NOT` work on one register. The full table,
with the 165 opcodes, is on the **Teoria** sheet and in the README.

### Editor colours

When loading or typing, each word is coloured according to what the
assembler understood. If a word turns **red** and is not `HLT` or `NOP`, the
assembler does not recognize it.

| Colour | What it is |
|---|---|
| Light grey italics | Comment |
| Bold purple | Label or label reference |
| Blue | `MOV` |
| Dark blue | `LOAD`, `STORE` and `[addr]` operands |
| Green | `ADD`, `SUB`, `CMP`, `INC`, `DEC` |
| Teal | `AND`, `OR`, `XOR`, `NOT` |
| Orange | Jumps |
| Red | `HLT`, `NOP` and any unrecognized word |
| Dark grey | `ORG` and `DB` |
| Magenta | Registers |
| Amber | Numbers |
| Dark green | `IN`, `OUT`, `[KBD]` and `[LCD]` |

### Minimal example

```asm
        LOAD AX, [NUM1]    ; AX = first number
        LOAD BX, [NUM2]    ; BX = second number
        ADD AX, BX         ; AX = AX + BX
        STORE [RES], AX    ; store the result
        HLT                ; stop the clock

        ORG 80h            ; data
NUM1:   DB 5
NUM2:   DB 3
RES:    DB 0
```

Press **LOAD** and then **RUN**: at `HLT`, `RES` (`082h`) holds 8.

### In the C/C++ subset («C++ (subconjunto)» sheet)

It is a **small subset of C/C++, not full C++**: the workbook translates it
into assembly for the ISA without external programs, and that assembly is
loaded like any program in the editor.

1. On the **C++ (subconjunto)** sheet, pick an example in the yellow cell and
   press **Abrir** (open), or type your code in the *Código C/C++* column,
   one statement per line.
2. **Compilar** (compile) translates without touching the simulator. It shows
   the assembly, the C line of each instruction and the variables with their
   address (`100h`, `101h`…). If there is an error, the message gives its
   line and marks it in red.
3. **Compilar y cargar** (compile and load) translates, copies the assembly
   to the simulator's editor and presses LOAD; then it takes you to the
   **Simulador** sheet.
4. Run it with **RUN** or **STEP** like any program.
5. Back on the C++ sheet, **Variables** shows each variable's value in
   memory, without counting accesses.

What it supports is in the sheet's own table. In short:

- **Types:** `int`, `char`, `unsigned char` and `uint8_t`, all 8-bit unsigned
  (0–255).
- **Declarations:** outside `if` and `while`.
- **Assignments:** `=`, `+=`, `-=`, `++` and `--`.
- **Expressions:** with `+` and `-`.
- **Conditions:** one comparison (`==`, `!=`, `<`, `>`, `<=`, `>=`),
  unsigned.
- **Control:** `if`/`else` and `while`, with the `{` on the same line;
  `int main() { … }` and `return 0;` are optional.

Arithmetic is modulo 256 (`255 + 1 = 0`). The generated assembly must fit in
the 40 lines of the simulator's editor.

A translation error does not touch the program already loaded. Typical
errors (the messages are in Spanish):

| Message | Meaning |
|---|---|
| `la variable y no está declarada` | `int y;` is missing before using it. |
| `el número 300 no cabe en 8 bits (0-255)` | Values go from 0 to 255. |
| `solo se admiten + y -` | There is no `*`, `/` or `%`. |
| `for no está admitido: usa while` | The same goes for `do`, `switch` and `break`. |
| `falta la } que cierra el while de esta línea` | A block is not closed. |
| `el ASM generado ocupa 43 líneas y el editor del simulador tiene 40` | The program has to be shorter. |

---

## 5. Execution controls

![The controls (Power, LOAD, STEP, STEP INSTR, RUN, PAUSE, RESET, the speed, Animar datos and the view buttons), the editor with example 1 and, on the right, the program catalog](img/crud-catalogo.png)

| Control | What it does |
|---|---|
| **LOAD** | Assembles the editor and loads the program into the swap's **virtual pages**. If you have just chosen another program in the catalog and have not edited the editor since, it loads that one, like the catalog's **Load**. Registers and PC at 0, RAM at `00h`, every page out of RAM, caches empty and counters at 0, keyboard queue and LCD empty. The first fetch will cause a page fault. |
| **STEP** | One **micro-operation** (one clock cycle). |
| **STEP INSTR** | Finishes the current instruction. |
| **RUN ▶** | Runs until `HLT` (or PAUSE). Past 20,000 cycles it stops and warns of a possible infinite loop. |
| **PAUSE ‖** | Stops RUN after the current micro-operation. |
| **↺ RESET** | Registers and PC at 0. Modified pages (`D = 1`) **go back to the swap first**, frames 0–6 are cleared to `00h`, the caches emptied and the queue and LCD emptied. The swap keeps the program and the data the run changed. |
| **Power** | Next to the title. Green *ON*: powered on; grey *OFF*: powered off (the Sequencer and the clock show `OFF`). Turning it off does to the memory what RESET does; turning it on is a cold start. |
| **Velocidad** (speed) | Slider from 1 (slow) to 10 (fastest); its label shows the value (*Velocidad 10/10*). |
| **Animar datos** (animate data) | Ticked, the value travels along the buses and each page-fault step is shown. Unticked, routes only light up and everything is much faster. |
| **Instrucciones / Ciclos T** | How many instructions and micro-operations the program has run. |

- **LOAD and RESET differ:** RESET keeps in the swap what the previous run
  wrote (example 1, for instance, leaves `NUM2` at 0), so repeating after
  RESET does not necessarily give the same results or counters. To repeat
  exactly, use **LOAD**.
- **While RUN is going**, pressing another button does not cut it halfway:
  the simulator stops the CPU after the current micro-operation and then does
  what the button asks, with no need to press it again. Console commands that
  change the CPU or the editor wait the same way.
- **Power shuts down in order:**
  - With RUN going, the CPU stops after the current micro-operation and then
    powers off. The shutdown replaces a pending button, and no other button
    replaces it.
  - Like RESET, it first sends the modified pages back to the swap and then
    clears the CPU, the RAM, the caches, the keyboard and the LCD.
  - The swap and the catalog are on the disk, so they are kept; so are the
    editor, the selected program and the view.
- **Turning it on** is a cold start: the program is still in the swap, and
  STEP or RUN execute it from PC 0. To start with the editor's program, press
  LOAD.
- **While it is off, these do nothing**: LOAD, STEP, STEP INSTR, RUN, RESET,
  the catalog **Load** buttons, **Assemble & Run**, the keyboard and editing
  the matrix, nor their console commands (`CARGAR`, `PASO`, `INSTR`,
  `EJECUTAR`, `RESET`, `TECLA`). They say so in the status bar, the keyboard
  notice or the console.
- **While it is off, these still work**: Power, the views, the editor, New,
  Open, Verify, Save, Delete, Restore examples, the matrix formats and the
  query commands.
- **Indicative RUN duration** without animation at speed 10, measured on the
  test computer: about 0.2 s per micro-operation. Example 1 (470 cycles)
  takes under 2 minutes; program 1 (582 cycles), about 2.

---

## 6. Program catalog

It is at the top of the **disk**:

- **Program:** — drop-down with the selected program. Its **Load** button
  copies that program to the editor and loads it (like LOAD).
- **Program catalog** — the list (`#`, *Program*, *Lines*, *Origin*:
  `example` for the workbook's programs, `edited` for an example saved with
  other text, in amber, and `user` for yours). **One click on a row**
  selects that program. With more than seven, the list scrolls so the
  selected one stays visible.

Below the list is the **CRUD editor**: create, read, update and delete
programs, and run them.

| Button | What it does |
|---|---|
| **New** | Empties the editor and the *Save as* name. If the editor has unsaved changes, the first click **only warns**; a second click in a row (or **Confirm**) discards them and **Cancel** keeps them |
| **Open** | Copies the selected program to the editor, without loading it, and puts its name in *Save as* |
| **Delete** | Asks «¿Borrar "X"?» (delete "X"?) and, with **Confirm**, removes the selected program. It also works on a workbook example |
| **Verify** | Assembles the editor **without loading it**: it touches neither the RAM, the swap nor the program already loaded. On an error it marks the line in red and reports it in the result row |
| **Load** | Opens the selected program and loads it into the virtual pages |
| **Assemble & Run** | Assembles **what is in the editor**, loads it and starts **RUN**, all in one click. On an assembly error it loads nothing, marks the line in red and does not start |
| **Save as:** + **Save** | Saves the editor under the name in the yellow cell **and saves the workbook**, so it is still there after reopening. If the name already exists (a workbook example or one of your programs), it asks «¿Reemplazar "X" con el editor?» (replace "X" with the editor?) |
| **Restore examples** | If any example changed or is missing, it asks and, with **Confirm**, brings back the 11 factory examples, with their text and their order. Your programs stay after them |

**The question.** Replacing, deleting, restoring and discarding changes ask
in the last row of the panel, in amber, with the **Confirm** and **Cancel**
buttons. Those buttons only appear when there is something to confirm:
- **Confirm** does what was asked.
- **Cancel** leaves everything as it was.
- Any other catalog button, choosing another program or typing in the
  editor also cancels the question.

There are no pop-up windows.

The result row, above the question, shows how the last action ended: green
if it went well, red if it is an error and amber if it is waiting for a
confirmation.

**A full cycle**, step by step:

1. **New** empties the editor and the *Save as* name:

   ![After New: the editor empty, Save as blank and the result row in green](img/crud-nuevo.png)

2. Type the program in the *Código* column, name it in **Save as** («Mi
   programa») and press **Save**. The list adds it with origin `user`:

   ![After Save: «Mi programa» in row 12 of the catalog, with 5 lines and origin user, and the editor with its code](img/crud-guardar.png)

3. Choose it and press **Delete**: the question appears in amber with
   **Confirm** and **Cancel**. **Cancel** keeps it in the catalog:

   ![After Delete: the question «¿Borrar "Mi programa"?» in amber with the Confirm and Cancel buttons](img/crud-borrar.png)

**Editing a workbook example.** Press **Open**, change the code and press
**Save** (the name is already there); confirm the replacement. The list
marks it as `edited`, and **Restore examples** brings back the original,
which the workbook keeps in a hidden factory copy.

### Workbook programs

| Program | What it shows | Result at `HLT` |
|---|---|---|
| 1. Multiplicación por sumas sucesivas (multiplication by repeated addition) | Loop with `CMP` + `JZ` | `PROD` (`082h`) = 15 (5 × 3) |
| 2. c = a + b | The example from the *C++ and ASM* slide | `c` (`082h`) = 8 (5 + 3) |
| 3. Mayor de dos números (larger of two numbers) | `CMP` + `JC` | `MAYOR` (`082h`) = 42 (of 23 and 42) |
| 4. Suma de un arreglo con [BX] (array sum with [BX]) | Indirect through BX: `LOAD DX, [BX]` in a loop and `STORE [BX], AX` | `SUMA` (`085h`) = 51 (3 + 7 + 12 + 20 + 9), `BX` = `85h` |
| **Programa 1** · A x B con CX y DX (desborde) | Four registers, a countdown loop (`DEC CX` + `JNZ`) and overflow (`CF`) | With `A = 12`, `B = 10`: `DX = 120`, `PROD = 120`, `DESB = 0`, `CF = 0` |
| **Programa 2** · Eco del teclado en el LCD (keyboard echo on the LCD) | Polling with `IN`, echo with `OUT` | The 8 keys appear on the LCD |
| **Programa 3** · Fallos de página y caché (FIFO/LRU) | 8 pages with 7 frames: replacement, write-back and caches | See the table below |
| **Programa 4** · Presión del swap (16 páginas) | All 16 swap pages with 7 frames: write-back and a full swap | See below |
| **Programa 5** · Del teclado al swap (write-back) (keyboard to swap) | A key read by `IN` up to the swap: dirty page and write-back | See below |
| **Programa 6** · Recorridos de la caché (L1/L2/RAM) (cache paths) | Fills, hits, write-through, LRU and inclusion in L1I, L1D and L2 | See below |
| **Programa 7** · Demostración de todos los componentes (every component) | One pass through every block: keyboard, LCD, ALU, buses, MMU, caches and swap | See below |

**Program 1, second input (overflow):** press **Open**, change `A: DB 12`
to `A: DB 30` in the editor and press **LOAD**. The ninth addition passes
255: `AX = 1`, `CX = 2` (2 turns were left), `DX = 14`; `PROD = 14`,
`DESB = 1`, `CF = 1`.

**Program 2:** load the program, type `ABCDEFGH` in the keyboard's *Type*
cell (Enter) or click those keys on the on-screen keyboard, and press RUN:
the LCD shows `ABCDEFGH` and the program reaches `HLT`. With 9 keys (change
`CANT: DB 8` to `CANT: DB 9` and press LOAD):

1. Type `ABCDEFGHI`: 8 go in and the ninth is **visibly rejected**
   (`Queue full (8 of 8): key 'I' rejected`), because the queue only has
   8 bytes.
2. Press RUN: the LCD echoes the eight and the program keeps waiting for the
   ninth (if nobody types, RUN would stop at 20,000 cycles).
3. Press **PAUSE**, type `I` (Enter) and press **RUN** again: the `I`
   appears at LCD position 0 (`IBCDEFGH`) and the program ends.

**Program 3:** choose the policy in *Policy* **after Load and before RUN**.
Exact results (calculated by hand in the README and checked by the tests):

| After LOAD | Faults | Evictions | Write-backs | L1I | L1D | L2 | RAM (lines / bytes) |
|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 | 33/8 | 2/14 | 0/22 | 20 / 2 |
| LRU | 15 | 8 | 1 | 35/6 | 2/14 | 0/20 | 18 / 2 |

With FIFO the code page (page 0) is the oldest and leaves; the fetch of
`DEC CX` (`012h`) faults and it has to come back. LRU keeps it, because every
fetch uses it.

**Programa 4:** it uses all 16 swap pages with only 7 frames.

1. **Load** program 4, choose the policy in *Policy* and press the **Disco**
   view, which shows the swap and the frame table.
2. Press RUN, or STEP INSTR to go page by page. Each `STORE` writes *k*·11h to
   page *k* (from `22h` on page 2 to `FFh` on page 15).
3. At `HLT`, compare the swap with the table:
   - pages 2–11 are already back in the swap with their byte (write-back);
   - pages 12–15 are still in RAM with `D = 1`, and in the swap they still
     hold `00h`;
   - page 2 came back from the swap into the RAM: `BX = 22h`.
4. Press **RESET**: pages 12–15 go back to the swap and the swap is full. The
   RAM is left empty.

| After LOAD | Faults | Evictions | Write-backs | At `HLT` |
|---|:---:|:---:|:---:|---|
| FIFO | 20 | 13 | 10 | `AX = FFh`, `BX = 22h`, `CX = 88h`; in RAM 1, 2, 8 and 12–15 |
| LRU | 18 | 11 | 10 | The same; LRU does not evict the code page while it is in use |

There is no page 16. The assembler rejects `STORE [200h], AX` and `ORG 200h`
(*máxima 1FFh*) and code outside `000h`–`0FFh`, and a failed LOAD leaves no
program loaded.

**Programa 5:** it follows a real key from the keyboard queue to the swap.

1. **Load** program 5 and choose the policy in *Policy*.
2. Type a key (*Type* cell or on-screen keyboard), for example `A`. If you
   press RUN first, the program waits for the key.
3. Press RUN, or STEP INSTR to go instruction by instruction, and watch the
   **Byte trace** panel, below the disk (**Todo** view). In order it marks:
   queue (`E0h`) → `IN` and MDR → `AX` → `STORE [040h]`: the MMU translates
   and the key reaches the RAM → page 2 dirty (`D = 1`).
4. After that `STORE`, the **RAM / swap** row turns red: the RAM holds the
   key and the swap still holds `00h` at `040h`. A `STORE` does not write to
   the swap.
5. When page 2 leaves the RAM, its write-back takes the key to the swap
   (stage 7) and the row turns green; `LOAD CX, [040h]` brings it back
   (stage 8).

| After LOAD | Faults | Evictions | Write-backs | Write-back of the key | At `HLT` |
|---|:---:|:---:|:---:|---|---|
| FIFO | 10 | 3 | 2 | At the fetch of `LOAD CX` (`015h`) | `AX = CX` = the key, `BX = 33h`; swap `040h` = the key |
| LRU | 9 | 2 | 2 | At `STORE [100h]` (`013h`) | The same |

With *Animar datos* each stage is highlighted in the panel, the queue and
the swap; without animation the same is recorded, without pauses. RESET or
Power before the write-back also send the page back to the swap (stage 7,
*RESET/Power*).

**Programa 6:** it shows the real cache paths.

1. **Load** program 6 and press the **Todo** view or zoom in on the *Cache
   hierarchy* zone. Under L2, the **Cache path** panel lists the latest
   events, newest first, and the detail of the last access.
2. Press STEP INSTR, or RUN with *Animar datos*, and follow each access:
   - the first pass fills L1I, L1D and L2 from the RAM;
   - `LOAD BX, [B]` hits in L1D;
   - each `STORE [B]` is write-through: L1D if it holds the line, L2 and
     always the RAM;
   - the second pass reuses L2 (L1 MISS, L2 HIT) and the RAM is not read.
3. `STORE [D]` does not load the line (no write-allocate): only the RAM
   changes.
4. The fetch at `018h` fills L2 and evicts `C`'s line, the least recently
   used, which **also leaves L1D** (inclusion): `LOAD AX, [C]` goes back to
   the RAM.

| After LOAD | L1I | L1D | L2 | RAM | At `HLT` |
|---|:---:|:---:|:---:|---|---|
| Hits / misses | 31 / 6 | 4 / 8 | 8 / 8 | 7 lines read and 5 bytes written | `AX = BX = DX = 33h`, `CX = 2` |

With *Animar datos* each access shows its path:

- a hit leaves L1 through the cache's data guide;
- a miss brings the line from L2, or from the RAM to L2 and L1;
- the L2 victim (and the L1 that loses it) is marked in salmon.

In a read served by the cache, the RAM paths do not light up. Without
animation the result is the same. Editing a byte of the matrix during a
pause invalidates its line, and the panel records it.

**Programa 7:** the demonstration of every component, in one pass.

1. **Load** program 7 and use the **Todo** view. Type `AB` (*Type* cell or
   on-screen keyboard); without keys, the program waits.
2. Press RUN with *Animar datos*, or STEP INSTR, and follow:
   - both keys leave the queue, `IN` puts them in `AX` and `BX`, and `OUT`
     shows them on the LCD;
   - `ADD CX, BX` gives `83h` with SF = 1 and OF = 1;
   - `STORE [SUMA]` causes a page fault and, with no write-allocate, only
     writes RAM;
   - the `LOAD` brings the line into L2 and L1D;
   - `STORE [TECLA]` hits in L1D and leaves the key in RAM with the page
     dirty (*Byte trace*, stage 6).
3. At `HLT`, `ADD DX, 7Dh` has given `00h` with ZF = 1 and CF = 1. Press
   **RESET**: page 2 goes back to the swap (`040h`–`041h` = `83 42`).
4. Press **Power** twice, type `CD` and press RUN: the program is still in
   the swap and ends with `DX = 04h` and CF = 1.
5. For what does not fit in this pass, follow the coverage matrix in the
   README (program 7): programs 3, 4, 5 and 6 and the C++ sheet.

| With `AB` | Result at `HLT` |
|---|---|
| Registers | `AX = 41h`, `BX = 42h`, `CX = 83h`, `DX = 00h`; ZF = CF = 1 |
| I/O | LCD `AB`; the queue, empty |
| MMU | 22 translations and 2 page faults, no evictions |
| Caches | L1I 16/3, L1D 1/2, L2 1/5; RAM, 4 lines read and 2 bytes written |

---

## 7. What you see while it runs

- **Editor:** the yellow line is the instruction being executed.
- **Phase indicator** (`FETCH`, `DECODE`, `EXECUTE`, `STORE`) and the
  **Microprogram** list: the current micro-operation in orange; the grey
  ones are done.
- **Control word** (under the Sequencer): the 32 signals of the control
  word, one box per bit: **orange** = `En` (drives its value onto a bus),
  **green** = `Ld` (loads), **purple** = a `MEM_R`, `MEM_W`, `IO_R` or `IO_W`
  line, **blue** = the ALU. Below, the word in hexadecimal and binary and the
  16-bit **vertical** word (source, destination, ALU operation and lines).
- **Buses:** **blue** addresses, **light blue** virtual address, **green**
  data, **purple** control. The active route lights up in **orange** and,
  with *Animar datos*, an amber tag carries the value. Dashed = idle.
- **Tri-state buffers:** next to each component on a bus, its value when
  enabled (`En`), `Ld` when it loads, `Z` when disconnected and `X` on a
  collision.
- **Bus rules:** if a pulse ever had two drivers on one bus, or two
  `MEM`/`IO` lines at once, the CPU stops, the status bar names the signals
  that collide, the control word panel shows `BUS COLLISION` and the FAULT
  lamp lights up. No ISA program causes it; LOAD or RESET lets you continue.
- **FAULT lamp** (Control Unit, below the clock): grey (`FAULT · none`)
  while there is no fault. A runtime fault stops the CPU and lights it red
  with the cause and the address: an invalid opcode, I/O with no device, the
  PC past `FFh`, executed data, an access to frame 7 or a collision. A red
  box outlines the cell in the matrix and the log adds a `FAULT` row. RESET,
  LOAD and Power turn it off (section 13).
- **Registers:** navy chips with their value; they flash amber when they
  receive a new one. **Flags**: `1` in navy when set.
- **ALU:** the **Op 1** (TMP1 or the PC) and **Op 2** (TMP2 or the constant
  1) selectors and the **Operation** chip (`ADD`, `SUB`, `INC`…).
- **External bus:** each lane's tag (`VA 080h`, `PA 20h`, `Read 07h`,
  `MEM_R=1 …`).
- **Control bus lines** (on the control lane): `RD`, `WR`, `IOR`, `IOW`,
  `CLK` and `RST`, **purple** with `1` when active. `CLK` changes on every
  micro-operation and `RST` lights up during RESET and Power (with *Animar
  datos* it stays visible for a moment).
- **Micro-operation log** (trace zone): the last 18 micro-operations, the
  newest on top. The **Log** sheet keeps all of them, with registers, flags
  and the control word (columns T, U and V).
- **Narration:** what just happened, in words (in Spanish).

---

## 8. Virtual memory: MMU, frame table and policy

![Virtual memory zone with program 4 and the Clock policy, after the eighth page fault: the frame table with R = 0 on pages 2 to 7, page 8 in frame 0, the MMU panel and the Clock policy with the hand on frame 1](img/clock-politica.png)

- **Swap area** (disk): 16 pages of 32 B, two rows of 16 bytes per page; on
  the right, each page and the frame holding it, or `-`. It is read-only:
  LOAD and paging fill it.
- **Frame table**: per page, `VPN`, `P` (present), `PFN` (frame), `D`
  (dirty, set by a `STORE`), `R` (referenced), the load order (FIFO) and the
  last use (LRU). **Click a row** to explore it: an orange box surrounds that
  page in the swap and, when it is in RAM, its frame in the matrix; the
  status bar gives its VA, the frame and its PA, `D`, `R`, the FIFO order and
  the last use, or says that the page is not in RAM (`P = 0`). It is only a
  query: it changes neither the table, the counters nor the CPU, it works
  with the simulator powered off and during RUN, and the box disappears with
  the next memory access.
- **MMU · VA → PA**: the translation of each access in hexadecimal and
  binary, `PA = PFN × 32 + offset` and the count of translations (`T`) and
  faults (`F`). A fault is marked in red and the notice says it, for example
  `Page fault: page 8 -> frame 0, evicts page 0 (FIFO)`.
- **Policy**: **FIFO**, **LRU** or **Clock** drop-down and the count of
  evictions and write-backs; with Clock, also the frame the hand points to
  (`hand → frame 3`). Change it before RUN; it applies to the next faults.

**Clock.** A hand goes round frames 0–6 in a circle; frame 7, the I/O frame,
never joins.
- Without a free frame, it looks at the page in the frame it points to.
- With `R = 1` (used since the last pass), the page goes to `R = 0` and the
  hand moves on: that is the second chance.
- The first page with `R = 0` leaves, and the hand stays on the next frame.

Example, in program 4: when it writes to page 8, every page has `R = 1`.
The hand goes round clearing R and page 0, the one in frame 0, leaves.
Later, `LOAD BX, [040h]` finds code page 1 with `R = 1`, saves it and
evicts page 10. Watch the `R` column of the frame table during a fault, with
STEP: you can see the hand clear it. LOAD, RESET and Power put it back on
frame 0.

The first fetch after LOAD faults on page 0. With *Animar datos* each step of
the fault is shown: choosing a frame (the lowest-numbered free one or the
victim), write-back if the victim had `D = 1`, bringing the page in and
invalidating its cache lines.

**Comparing the three policies.** Use program 3, which goes twice over the
same pages with only 7 frames:
1. Click **Load** on *Programa 3 · Fallos de página y caché (FIFO/LRU)*.
2. Choose the policy in **Policy** and click **RUN**.
3. On reaching `HLT`, read the faults (`F`) on the MMU panel and the
   evictions and write-backs in *Policy*.
4. Start again from **Load** with the other two policies. RESET does not
   work for comparing: it keeps in the swap what the previous run wrote.

| Policy | Faults | Evictions | Write-backs |
|---|:---:|:---:|:---:|
| FIFO | 17 | 10 | 1 |
| LRU | 15 | 8 | 1 |
| Clock | 16 | 9 | 1 |

The README compares the three policies [fault by fault](../README_EN.md#the-three-policies-on-the-same-reference-string),
with the `R` and `D` bits of each frame and the write-back of page 4.

---

## 9. Cache panels

![The L1I, L1D and L2 panels after program 6: their lines, the hits and misses of each level and, below, Cache path with the real path of the latest accesses](img/caches.png)

Three tables, **L1I** (instruction fetches), **L1D** (data) and **L2**
(unified, 4 lines, LRU):

- Columns: `V` (valid), `Tag`, `Line` (line address), the **8 bytes** and, in
  L2, the **LRU** order and last use.
- Above each table, the last access: **`HIT`** in green, **`MISS`** in red or
  `-` when that level was not involved; hits, misses and hit rate.
- Below, the note of the last access (`D 81h: L1D MISS, L2 HIT → L2`) and,
  under L2, the traffic with the RAM (lines read and bytes written).
- With *Animar datos*, the incoming line travels from the RAM to L2 and from
  L2 to L1.

The caches are **write-through without write-allocate** and **inclusive**;
the I/O frame (`E0h`–`FFh`) bypasses them. LOAD and RESET empty them.

---

## 10. RAM matrix and inspector

The **Memoria** view with example 1 loaded, in the four matrix formats:

| Hexadecimal | Binary |
|---|---|
| ![The RAM matrix in hexadecimal: code in blue, data in green and the PC border](img/memoria-hex.png) | ![The same matrix in binary, two lines per cell](img/memoria-bin.png) |

| Decimal | Mnemonic |
|---|---|
| ![The same matrix in decimal](img/memoria-dec.png) | ![The same matrix in mnemonic form: each opcode with its instruction](img/memoria-mnem.png) |

- **256 physical bytes**: the row is the high hexadecimal digit (`00`…`F0`)
  and the column the low digit (`0`–`F`); the cell in row `80`, column `2`
  is `82h`.
- **8 frames of 32 B**, two rows each, with a thick line between frames. On
  the right, `M0`…`M7` and the page each frame holds (`P4`) or `-`. **Frame
  7** (`E0h`–`FFh`, light green) is the I/O frame: keyboard queue, LCD buffer
  and reserved.
- **Code and data:** every byte is tinted by its origin, which the loader
  keeps in the swap: **blue** = opcode (the first byte of each instruction,
  also in bold), **light blue** = operand, **green** = data (declared with
  `DB`, or a byte other than `00h` written while running, by `STORE` or by
  hand). Free bytes keep their frame's tint, white or blue-grey, and frame 7
  its light green. When a page is brought in or evicted, the tint follows
  the page the frame holds. The legend is below the matrix.
- **Colours on top of the tint:** thick blue border = cell the PC points to;
  yellow = last cell read; salmon = last cell written.
- **Cell inspector** (*Inspector de celda*, below the matrix): select a cell
  and it shows its physical address and the virtual address it holds, and
  the byte in hexadecimal, binary, decimal and as an instruction.
- **Formats for the whole matrix:** the inspector labels **Hexadecimal**,
  **Binario** (binary), **Decimal** and **Mnemónico** (mnemonic) are
  buttons; the selected one turns dark. Binary and mnemonic use **two
  lines** per cell (for example `0001` over `0000`, or `STORE` over `AX`).
  LOAD and RESET return to hexadecimal.
- **Live editing:** type a byte into a cell: `3F` or `0x3F` (hexadecimal),
  `#63` (decimal) or `00111111b` (binary). With the matrix in **binary**, up
  to 8 `0`/`1` digits without the `b` are enough; in **decimal**, a number
  0–255 without `#`. Each edit is logged (`EDIT`) and invalidates the cache
  line of that address.

> An edit changes the **physical RAM**: it lasts while that page stays in its
> frame. The page is not marked as modified, so **RESET or an eviction
> discards it**. To change a value permanently, change it in the editor
> (`DB`) and press LOAD.

---

## 11. Keyboard, queue and LCD

![E/S view after program 2 with «HOLA CPU» in the queue: the keyboard with the queue already read, the LCD showing HOLA CPU, the console and the on-screen keyboard](img/vista-es.png)

**Keyboard** (*Keyboard · 8-byte queue in RAM (E0h–E7h)*):

1. Type text in the **Type:** cell and press **Enter**. Each character
   enters the queue as its ASCII code and the cell is cleared.
2. The queue row shows the 8 bytes (`E0h`–`E7h`) with the character and its
   value; **H** marks the head (what `IN` will read next) and **T** the tail
   (where the next key goes). *In queue* says how many there are.
3. With the queue full (8 of 8), the next key is **visibly rejected**:
   `Queue full (8 of 8): key 'I' rejected`. Only printable ASCII characters
   are accepted.
4. During `IN`, **En_KBD** lights up: the keyboard drives the queue head onto
   the data bus. With an empty queue, `IN` returns `00h`.

**On-screen keyboard** (*On-screen keyboard*, below the LCD and the console):

- A click on a key puts its byte into the queue, just like typing it in
  *Type* (`A` = `41h`, `a` = `61h`, `0` = `30h`, **Space** = `20h`). The
  panel's arrow leads up to the queue.
- **Caps** switches between upper case (as the workbook comes) and lower
  case.
- **Shift** applies to the next key and then releases itself: `1`–`0` give
  `! " # $ % & / ( ) =`, `, . -` give `; : _` and letters come out in the
  other case. Press it again to cancel it.
- **Backspace** deletes the last key still in the queue (the one `IN` has
  not read yet); with an empty queue it warns
  `Nothing to delete: the queue is empty`.
- The labels show what each key will give; Caps and Shift turn green while
  active. LOAD and RESET do not change them.
- With the queue full, the key is rejected the same way: the same message,
  flash and beep.
- There are no accents, `ñ` or other symbols (they are not ASCII or not on
  the keyboard): for other ASCII characters, use the *Type* cell or the
  console's `TECLA` command.

**LCD 8×1** (*LCD 8×1 · video buffer in RAM (E8h–EFh)*):

- The *Screen* shows the 8 bytes of the `E8h`–`EFh` buffer; the **cursor**
  marks the next position. After `EFh` it wraps to `E8h`: ten characters
  `ABCDEFGHIJ` show as `IJCDEFGH`.
- During `OUT`, the **Ld_LCD** latch opens and the byte on the bus goes to the
  cursor position; the panel shows the last write.
- Writing a byte into `E8h`–`EFh` of the matrix changes the screen.

LOAD and RESET empty the queue and the buffer and put the cursor at `E8h`.

---

## 12. System console

![The console after the commands ESTADO, REG, MEM 80h 4 and PAGINAS: each command in green and its answers in cyan](img/consola.png)

Next to the keyboard and the LCD: black background, **19 lines** in view and
a 400-line history. Type the command after `>` and press **Enter** or
**Send**; the input clears for the next one. Colours: **green** the command
and what went well, **cyan** information, **amber** warnings and **red**
errors (an unknown command answers in red with a hint to `AYUDA`).

Each command calls the same routine as its button or panel and says what it
did and where to look. Commands are in Spanish with English aliases:

| Command | Alias | Arguments | What it does |
|---|---|---|---|
| `AYUDA` | `HELP` | | lists the commands |
| `LIMPIAR` | `CLEAR` | | clears the console |
| `ESTADO` | `STATUS` | | CPU and program status |
| `CATALOGO` | `CATALOG` | | disk programs: `[n]` and the selected one with `*` |
| `ABRIR` | `OPEN` | `n` | opens program `n` (or by name) in the editor |
| `VERIFICAR` | `VERIFY` | | assembles the editor without loading it |
| `CARGAR` | `LOAD` | | loads the selected program into the virtual pages |
| `PASO` | `STEP` | `[n]` | `n` micro-operations (STEP) |
| `INSTR` | `INSTR` | | one full instruction (STEP INSTR) |
| `EJECUTAR` | `RUN` | | the program until `HLT` or PAUSE (RUN) |
| `PAUSA` | `PAUSE` | | stops a running RUN |
| `RESET` | `RESET` | | registers and PC to zero (RESET) |
| `REG` | `REGS` | | registers and flags |
| `MEM` | `MEM` | `addr [n]` | `n` bytes from virtual address `addr` |
| `PAGINAS` | `PAGES` | | pages in RAM, frames and MMU counters |
| `CACHE` | `CACHE` | | L1I, L1D and L2 lines and counters |
| `TECLA` | `KEY` | `text` | types the text into the keyboard queue (8 B) |

`TECLA abc` leaves `61 62 63` in `E0h`–`E2h`; whatever does not fit in the
queue, or is not printable ASCII, appears in red with the reason. The LCD is
still the programs' output: the console does not replace it.

---

## 13. Error messages

**When assembling** (below the editor; the offending line is marked in red;
messages are in Spanish):

| Message | What happened |
|---|---|
| `Instrucción desconocida: XXX` | Unknown mnemonic (section 4). |
| `Combinación no soportada: MOV …` | That operand pair is not in the ISA (for example `MOV CX, CX`). |
| `INC necesita un registro (AX, BX, CX o DX): …` | `INC`, `DEC` and `NOT` only work on a register. |
| `Nombre reservado como etiqueta: DX` | Registers, mnemonics and `KBD`/`LCD` cannot be labels. |
| `Etiqueta inválida: …` | The label has characters that are not allowed. |
| `Etiqueta repetida: …` | Two lines use the same name (case-insensitive). |
| `Etiqueta no definida: …` | A label that does not exist is used. |
| `No cabe en 8 bits (máximo 255)` · `Negativo fuera de rango (mínimo -128)` | The number does not fit in a byte. |
| `Valor inválido: …` | The number cannot be read (for example `12x`). |
| `Una dirección no puede ser negativa: -…` | A negative `[addr]` or `ORG`. |
| `Dirección fuera del espacio virtual (máxima 1FFh)` | An `[addr]` beyond `1FFh`. |
| `Dirección de ORG inválida (000h-1FFh)` | The `ORG` is outside the virtual space. |
| `Se sale del espacio virtual (más allá de 1FFh)` | A `DB` ends after `1FFh`. |
| `Solapamiento: la dirección XXXh ya está ocupada` | Two `ORG` blocks overlap. |
| `El código debe ir en 000h-0FFh (páginas 0-7); …` | An instruction after an `ORG 100h` or higher: only data fits there. |
| `El destino de un salto debe estar en el código (000h-0FFh)` | A jump points beyond `0FFh`. |

**When running** (status bar):

| Message | What happened |
|---|---|
| `Opcode inválido XXh en YYh. ¿Se está ejecutando un dato?` | The byte is not an ISA instruction (FAULT `OPCODE`). |
| `FAULT en XXh: opcode YYh de E/S sin dispositivo (solo KBD y LCD tienen puerto).` | A `B8h`–`BFh` byte (FAULT `PUERTO`). |
| `FAULT: el PC pasó de FFh a 00h sin un salto. ¿Falta un HLT al final del código?` | The code went on past `0FFh` (FAULT `PC`). |
| `FAULT en XXh: el PC busca un dato (DB) como instrucción. ¿Falta un HLT o un salto antes de los datos?` | The PC reached a `DB` (FAULT `DATO`). |
| `FAULT: acceso de memoria a XXh (VA YYYh), en el marco 7 de E/S.` | Frame 7 guard (FAULT `RESERVADA`). |
| `Colisión de buses en XXh: … La CPU se detiene.` | A bus rule was broken (section 7; FAULT `BUS`). |
| `CPU detenida por un FAULT (…). RESET, LOAD o Power lo apagan.` | STEP or RUN while a fault keeps the CPU stopped. |
| `RUN detenido tras N ciclos: ¿el programa tiene un bucle infinito?` | RUN passed 20,000 cycles without `HLT`. |
| `Valor inválido '…': escribe un byte en hexadecimal…` | What was typed into the matrix is not a valid byte; the cell returns to its value. |

**FAULT lamp.** Every runtime fault stops the CPU and lights the Control
Unit's lamp red, below the clock (it shows in the CPU and Demo views), with
the cause and the address. A red box outlines the matrix cell, if its page
is in RAM, and the Log sheet adds a red `FAULT` row after the
micro-operation that saw it. RESET, LOAD and Power turn it off.

| Cause | Lamp | When |
|---|---|---|
| `OPCODE` | `Invalid opcode XXh` · `at YYh` | `D1` decodes a byte that is not an ISA instruction. |
| `PUERTO` | `No I/O port: XXh` · `at YYh` | `D1` decodes `B8h`–`BFh`: nibble `B` is the I/O group, but only `B0h`–`B7h` have a port (`KBD` = 00h for `IN`, `LCD` = 01h for `OUT`). |
| `PC` | `PC ran past FFh` · `FFh → 00h` | The 8-bit PC went from `FFh` to `00h` when incremented and no jump loaded it. The next fetch (`F1`, or `D2` if a 2-byte instruction was at `FFh`) does not reach the bus. |
| `DATO` | `Fetched data` · `at XXh` | `F2` brings a byte the loader marked as data (`DB`, green in the matrix). |
| `RESERVADA` | `Reserved area XXh` · `VA YYYh` | A memory access (`E2` of `LOAD`, `S1` of `STORE`, also with `[BX]`) to a page that sat in frame 7. `F0h`–`FFh` is the reserved area, and `E0h`–`EFh`, the queue and the LCD buffer, are only used through `IN` and `OUT`. The MMU never assigns frame 7, so no program gets here: it is a guard, which section 54 of `Verificar.ps1` tests by forcing the table. |
| `BUS` | `Bus collision` · `at XXh` | A bus rule is broken (section 7). |

No catalog program or editor example that ends in `HLT` lights the lamp
(section 54).

Example: `MOV AX, 1` followed by a `DB 7`, with no `HLT`. The PC reaches the
data and `F2` brings it:

![CPU view after the DATO fault: the red lamp with «Fetched data at 02h», the narration and the FAULT row on top of the log](img/fault-lampara.png)

![The RAM matrix with cell 02h outlined in red: the data the PC tried to execute](img/fault-celda.png)

---

## 14. Quick recipes

**Try a single operation**

```asm
        MOV AX, 200
        ADD AX, 60      ; 260 does not fit: CF = 1 and AX becomes 04h
        HLT
```

**Repeat something N times**

```asm
        MOV BX, 5
bucle:  DEC BX
        JNZ bucle       ; repeat while BX is not 0
        HLT
```

**Choose between two paths**

```asm
        LOAD AX, [NUM1]
        CMP AX, 10
        JC menor        ; CF = 1 if AX < 10
        MOV BX, 1
        JMP fin
menor:  MOV BX, 0
fin:    HLT

        ORG 80h
NUM1:   DB 7
```

**Wait for a key and show it**

```asm
espera: IN AX, [KBD]
        CMP AX, 0
        JZ espera       ; empty queue: read again
        OUT [LCD], AX
        HLT
```

**Compare FIFO and LRU:** load program 3, choose **FIFO** in *Policy*, RUN
and note the counters; press **Load** again (not RESET), choose **LRU** and
repeat. Compare with the table in section 6.

**Watch a page fault step by step:** LOAD, tick *Animar datos* and press
**STEP** twice: the `F2` fetch faults on page 0, which enters frame 0.

---

## 15. Demonstration script

1. **Before:** unblock the file, open it, enable content and maximize Excel.
   Press **Todo** to orient the audience.
2. **Instruction cycle:** load example 2, press the **Demo** view and
   advance a couple of instructions with **STEP**: clock, phase, control
   word and log on the same micro-step. Then press **Vista CPU** to show the
   registers, buses and tri-state buffers.
3. **Virtual memory:** load program 3 with *Animar datos* and show the first
   fault with STEP; then untick *Animar datos*, choose the policy and press
   RUN. Compare FIFO and LRU with the table in section 6.
4. **Caches:** during program 3, the view with the L1I, L1D and L2 panels
   (HIT/MISS, rates and lines travelling).
5. **I/O:** load program 2, type in *Type* (or click the keys of the
   on-screen keyboard) and press RUN; show the queue in `E0h`–`E7h` and the
   LCD. Try the rejected ninth key.
6. **Matrix:** **Memoria** view and the four formats; edit a byte and run it.
7. **Console:** `AYUDA`, `PAGINAS`, `CACHE` and `TECLA` as a summary.

RUN without animation is the fastest; the timings in section 5 help avoid
waiting in front of the audience.
