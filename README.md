# Why do two Canvas grade totals disagree?

A student has 8/10 on a brief and 40/50 on a portfolio. The 40-point lab is blank. In a posted, points-based Canvas course, the current score is **80%**. The final score calculation gives **48%**. Before explaining that difference to a student, find out what happened to the lab.

[Download the practice workbook](https://bulldo.gs/downloads/canvas-gradebook-review.xlsx?utm_source=github&utm_medium=canvas_lms_topic&utm_campaign=gradebook_review) or [download the same workbook from the GitHub release](https://github.com/bulldo-gs/canvas-gradebook-review/releases/latest/download/gradebook-review.xlsx). In Google Sheets, choose **File → Import → Upload** and open the downloaded XLSX in a new spreadsheet. It also opens in Excel. The six records are fictional.

## Run the grade-return exercise

Open **Grade review** and change the blue lab cell **C5**. The 10-, 40- and 50-point assignments have different weights in points. Adding assignment percentages would give the wrong answer.

| Lab entry | Current Score | Final Score | What the reviewer does |
| --- | --- | --- | --- |
| Empty | 48/60 = 80% | 48/100 = 48% | Find the missing decision for the lab. |
| Numeric zero | 48/100 = 48% | 48/100 = 48% | The posted zero already counts in both. |
| EX | 48/60 = 80% | 48/60 = 80% | An approved excuse removes the assignment from both totals. |

Now check **Birch**. Both scores are zero, even though two assignments are blank. The last column still sends those assignments for review. Try entering 41 for Cedar’s 40-point lab to see how the sheet handles an out-of-range entry.

The Facilitator tab gives four minutes of prompts for a faculty workshop. This exercise uses one unweighted group with posted assignments and no overrides, extra credit, drop rules or grading periods. Institutional rules determine what to do about a real blank. For example, UNH Durham requires a review before its WebCat grade transfer. Use your institution’s approved systems for actual grades.

- [Canvas instructor guide on viewing ungraded work as zero](https://community.instructure.com/en/instructure/kb/articles/660831-unknown)
- [UNH Durham’s Canvas-to-WebCat procedure](https://td.usnh.edu/TDClient/60/Portal/KB/PrintArticle?ID=1344)
- [A student’s question about a blank holiday attendance grade](https://www.reddit.com/r/canvas/comments/1u7k9bj/how_does_an_omitted_grade_work_in_canvas/)
- [The original zero-or-blank Sheets lesson](https://www.youtube.com/shorts/z2mX0t3hOgQ)

The workbook is original to bulldo.gs. To rebuild it, install XlsxWriter and run `python3 build.py`.
