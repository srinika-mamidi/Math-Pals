# Math Pals

A sideways phone app for kids, built automatically from `slides/MATH_SLIDES.pptx`.

Every time the PowerPoint in `slides/` changes, GitHub rebuilds the app and publishes it to the website (about 5–8 minutes). Watch it in the **Actions** tab: green check = live.

## Updating the slides

1. Edit your PowerPoint as usual (add, remove or reorder slides).
2. Replace `slides/MATH_SLIDES.pptx` with the new file. Keep **one** `.pptx` in that folder; the file name doesn't matter.
   - The deck is ~78 MB, which is too big for GitHub's website uploader (25 MB). Use **GitHub Desktop**: open the repo, copy the new file over the old one in the `slides` folder, write a short summary, click **Commit to main**, then **Push origin**.
   - GitHub refuses single files over 100 MB. If the deck grows past that, ask for Git LFS to be set up.
3. Wait for the green check in **Actions**, then refresh the website.

### What happens to existing questions

Each slide is recognised by its **text** (or by its pictures if it has no text), not by its number. So:

- Adding, deleting or moving slides keeps every existing question on the right slide.
- New slides appear automatically as info slides inside the lesson they come after.
- **If you change the text on a slide that has a question, the app no longer recognises it.** The slide still shows, but its question disappears. Put the question back with speaker notes (below).

## Adding questions and lessons with speaker notes

Type these in a slide's **speaker notes**. Notes always win over the saved questions.

**A number answer** (kid types it on the number pad):

```
Q: Sally has 12 cards and gets 13 more. How many now?
A: 25
WHY: 12 + 13 = 25.
```

**A tap-the-answer question:**

```
Q: Which shape is in fourths?
OPTIONS: Triangle | Square
A: Square
WHY: The square has 4 equal parts.
```

**A "would you rather"** (no right answer, just leave out `A:`):

```
Q: Would you rather be a bird or a fish?
OPTIONS: A bird | A fish
```

**More than one question on a slide:** start each one with its own `Q:` line.

**Time-style answers:** `A: 6:15` makes two boxes (6 and 15).

**Start a new lesson** at this slide (it gets its own card on the home screen):

```
LESSON: Shapes | Circles, squares and triangles
```

**Leave a slide out** of the app (teacher-only slides): `SKIP`

**Hide the answer written on the slide** until the kid answers: `HIDE: 25` (hides that exact text).

Optional: `HINT: Count by 5s.` shows a hint under the question.

## Files

| Path | What it is |
| --- | --- |
| `slides/` | The PowerPoint. Replace it to update the app. |
| `app/questions.json` | Saved lessons and questions, matched to slides by their text. |
| `app/template.html` | The app itself (layout, buttons, stars). |
| `tools/build.py` | Turns the PowerPoint into the website. |
| `.github/workflows/build.yml` | Runs the build and publishes on every change. |

Build it on your own computer (needs LibreOffice, poppler and `pip install lxml pillow`):

```
python tools/build.py slides/MATH_SLIDES.pptx site
```

Each build also saves the finished website as a download: **Actions → the latest run → Artifacts → math-pals-site**.
