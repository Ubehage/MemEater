# MemEater v2 (2.3.2)  

MemEater is a lightweight, portable utility for stress-testing Windows memory handling.  
It is designed to intentionally overload system memory, allowing users and developers to observe how Windows behaves under low-memory conditions.

## Features

- **Portable and Lightweight:** No installation or dependencies required—just run the executable.
- **Built with Visual Basic 6:** 100% native, no .NET or runtime requirements.
- **Custom Memory Load:** 
  - Fill all physical RAM in one click (all of it but 1GB, which is left for Windows). The eaten pages are kept active, so Windows has to move everything else to the pagefile.
  - Consume memory in 1GB increments, also beyond the physical RAM.
  - Release memory in 1GB decrements.
  - Instantly release all consumed memory.
  - Optionally lock the eaten memory in RAM, so Windows cannot move it to the pagefile at all.
- **Real-Time Stats:** 
  - Displays physical RAM and committed memory usage.
  - Shows the target, how much is eaten and how much of it is in RAM, and the number of memory-consuming processes.
- **Safe to Use:** All memory can be released with a single click. The memory is always freed when MemEater closes, also if it crashes or is ended from the Task Manager.

## Intended Use

MemEater is intended for:
- Developers and IT professionals who need to test how their applications or systems behave under memory pressure.
- Stress-testing Windows memory management, paging, and stability.
- Educational purposes and controlled experiments.

**Warning:** Running MemEater will intentionally make your system unstable or unresponsive by consuming large amounts of memory.  
Use with caution and save your work before starting any test.

## Screenshots

### Normal Memory Usage
![MemEater normal memory usage](./screenshot1.png)

### Memory Fully Consumed (Stress Test)
![MemEater memory fully consumed](./screenshot2.png)

## Usage

1. Download and run the executable on a modern Windows system.
2. Use the buttons to:
    - **Fill RAM:** Eat all physical RAM but 1GB.
    - **Consume 1GB:** Gradually increase memory usage. Click it several times to eat several GB.
    - **Release 1GB:** Gradually decrease memory usage.
    - **Release all consumed memory:** Frees all memory used by MemEater.
    - **Lock the eaten memory in RAM:** Windows may refuse to lock all of it; MemEater then says so, keeps what is locked and eats the rest without locking. It tries to lock again after memory is released.
3. Observe system behavior and memory stats in real time.

## Recent Changes (23. Dec 2026, version 2.3.2)

### Common controls
- MemEater now sets up the Windows common controls the same way as the other PowerTools. The standard window classes are no longer set up by MemEater; they were not set up before 2.3.1 either. Nothing changes in the window.

## Earlier Changes (23. Dec 2026, version 2.3.1)

### Fixes
- The Windows common controls are now set up with the right values. Some of them were written as decimal numbers instead of hexadecimal, so the wrong set of controls was set up. Nothing changes in the window.
- MemEater keeps the common-controls library loaded until it has closed, so the corrected setup cannot make it crash on closing.

## Older Changes (10. Dec 2026, version 2.3.0)

### Smaller window, new memory-eating processes
- The buttons now change one target amount, which MemEater keeps eaten. "Consume all RAM now" is now "Fill RAM": all physical RAM but 1GB.
- The "Consume Multiple GB..." and "Release Multiple GB..." buttons and their input boxes are gone: click "Consume 1GB" or "Release 1GB" several times instead.
- New option: lock the eaten memory in RAM.
- The memory-eating processes are now tied to MemEater by Windows itself: when MemEater closes, crashes or is ended, they end at once and the memory is freed.
- A process that cannot get its memory no longer shows an "Out of memory" error; MemEater says that Windows refused more memory.
- The status shows the target, the eaten memory and how much of it is in RAM.

### Fixes
- Sizes no longer show many decimals on Windows with a "." as decimal separator (e.g. English).
- Exactly 1GB is no longer shown as "1G".

## Older Changes (4. Dec 2026, version 2.2.0)

### Drawing and mouse handling
- All controls now draw with the Windows GDI on an off-screen bitmap instead of VB's drawing methods. The window looks the same.
- Mouse handling moved to a central module: a button no longer stays highlighted when another window opens over it.

## Older Changes (21. Jan 2026)

### Optimized memory consumption.
- Fixed a race condition that occurs when many consumers try to allocate large amounts of memory at once.
- Consumers can stop consuming and instantly release all memory.

### Sleep and Hibernation awareness
- When Windows enters a suspended state, all consumers will stop their activity and automatically resume when the system wakes up.

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.

---

> **Disclaimer:**  
> MemEater is provided as-is, with no guarantee of fitness for any particular purpose. The author is not responsible for any data loss or system instability caused by its use. Use at your own risk.