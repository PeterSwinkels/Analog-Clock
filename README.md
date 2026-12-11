
AnalogClockControl (VB6)


A simple analog clock written as a Visual Basic 6 UserControl. This project is intended as a clear example of how to apply basic mathematical and graphical principles in VB6, and serves as a handy starting point for building your own clock application.


What This Example Demonstrates


• Trigonometry in VB6: Calculating coordinates on a circle using Sin(), Cos(), and radians (PI) to draw both the clock face markings and the moving hands.

• Flicker-Free Drawing: Instead of clearing the entire drawing surface every second with Cls, the previous hands are erased by redrawing them in the background color before drawing the new positions.

• Mouse and Keyboard Interaction: Converting X and Y mouse coordinates back into hours and minutes on the clock face, as well as adjusting the time using the keyboard.

• UserControl Structure: Using Option Explicit, constants, a custom Type structure, and a Timer inside a reusable VB6 control.



Controls


On startup, the clock automatically synchronizes with the current system time. You can also adjust the time manually:

• Left-click (near the edge of the clock face): Sets the hour.

• Right-click (near the edge of the clock face): Sets the minute.

• Middle-click (near the edge of the clock face): Sets the hour and resets the minutes to 00.

• + key (numeric keypad): Advances the time by 1 minute.

• Shift + + key: Advances the time by 1 hour.


Usage


1. Open your project in Visual Basic 6.

2. Add AnalogClockControl.ctl to your project (Project > Add User Control).

3. Place the AnalogClockControl from your Toolbox onto a Form and run the project.


Customization & Extensions


Feel free to use, modify, and expand this code as a basis for your own projects (for example, by adding alarms, time zones, clock numbers, or dynamic resizing).


