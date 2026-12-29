# Lecture Timeline

A PowerPoint macro that draws a timeline at the bottom of every slide. It shows students where they are in the lecture, what has passed, and what is still to come.

![A slide is moved, the macro runs, and the timeline changes](timeline.gif)

*A drawing that shows how it works.*

- Each dot is a slide. The large ring is the slide you are on.
- Diamonds are slides where students take part, such as a quiz or a discussion.
- Words above the line are the parts of the lecture. Words below the line are the activities.
- Black has passed. Grey is still to come.

If you move, add or remove slides, run the macro again and the timeline is drawn again from the new order. It does not update by itself.

## Install

1. Download `LectureTimeline.bas` from the [latest release](https://github.com/mranbuilds/lecture-timeline/releases/latest).
2. Open your presentation in PowerPoint and open the Visual Basic Editor. On a Mac, choose **Tools > Macro > Visual Basic Editor**. On Windows, press **Alt+F11**.
3. Choose **File > Import File** and pick `LectureTimeline.bas`.
4. Save the presentation as a macro-enabled file (`.pptm`).

## Write the words

The macro reads the words from the speaker notes. Put them on a line of their own, for example at the end of the notes.

| Line in the notes | What it does |
|---|---|
| `part: story` | Starts a new part. The next slides belong to it until another `part:` line. |
| `activity: quiz` | Marks this one slide as an activity and gives it a diamond. |

`Example.pptx` has these lines in its notes, and its timeline is already drawn. The file does not contain the macro.

## Run

Open the list of macros, choose **LectureTimeline** and click **Run**. On a Mac the list is under **Tools > Macro > Macros**. On Windows, press **Alt+F8**.

## Change the look

These lines are at the top of the code:

| Name | Meaning |
|---|---|
| `SizePercent` | Size of the timeline. 80 is smaller, 120 is bigger. |
| `WordBefore`, `WordAfter` | The words at the two ends of the line |
| `LabelTop`, `LabelBottom` | The two words in the grey box |
| `FontMac`, `FontWindows` | The font on each system |

## Good to know

- Leave some empty space at the bottom of your slides.
- Hidden slides are not counted.
- Every shape that the macro draws has a name that starts with `tl_`. The macro deletes all shapes with such names before it draws, so do not use `tl_` in the names of your own shapes.
- Keep the words short. Long words close to each other can overlap.
- Tested in PowerPoint for Mac. Not tested on Windows.

## Licence

MIT. See `LICENSE`.
