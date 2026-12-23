# Ubehage's Bit Manipulator v1.1.3

A small and portable program for flipping or removing a single bit anywhere in a file.  

## Screenshot
![Main Window](./screenshot.png)

## Safety notice
- This program has no warning dialogs, nor does it ask you if you are sure what you are doing.
  It does exactly what you ask it, immediately.
- Remember to take backup of important data.

## Recent changes
- 1.1.3
  - The Windows common-controls library now stays loaded until the program has closed, so it can never be unloaded while the window still uses it. This is the same common-controls setup as in every PowerTool.
- 1.1.2
  - "Let me select the target file" only accepted a file that already existed. It now opens a "Save As" dialog, so you can type a new name.
  - The program crashed if reading or writing failed, and "Retry" could never succeed.
  - A mistyped source file name could create a new, empty file.
  - Pasting text into the byte or bit box could crash the program. The boxes now take digits only, and Ctrl+C, Ctrl+V and Ctrl+X work in them.
  - The default new file name was wrong when a folder name contained a dot, and ended with a dot when the file had no extension.
  - The byte position is now checked against the real file size before anything is written.
  - "Autoselect a random byte" could not reach every byte in files larger than 16 MB.
  - The window title showed the version as "1,1.1".
  - Buttons and checkboxes could stay highlighted after switching to another window.
  - On Windows XP, message boxes showed the wrong icon.
- 1.1.1
  - On very large files, the program could crash due to limitations in filesize.  
    Added true 64bit support to large files.
- 1.1.0
  - Fixed removing a single bit.
  - Added a few new features:
    - Optional browse for a new target file. The program will automatically make a new filename and save it.
	- Option to keep the window on top of all other windows.
  - A few minor design changes.
- 1.0.2
  - When copying to a new file, the program would crash if the byte edited was the first or last byte.
  - Known problems:
    - If you remove the first bit in a byte, the result might not be as expected.  
	  I am looking into that.

## License
Copyright © Ubehage 2026.  
MIT License. All code is free to use and modify.