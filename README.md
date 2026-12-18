# Board Presenter

A web page that opens PowerPoint files (`.pptx` and `.ppt`) and presents them full screen on a touch board. Files opened from the board or a USB stick are read in the browser and are not uploaded anywhere.

**Open it on the board:** https://itzgosho.github.io/board-presenter/

## Hosting

The page is served by GitHub Pages from the `main` branch. Pushing to `main` updates it within a minute or two. If you copy or rename the repository, update the `github-repo` line near the top of `index.html`, which tells the home screen where the `decks` folder is.

## Get a presentation onto the board

- **USB stick or downloaded file:** tap **Open a presentation** and choose it.
- **Through GitHub:** upload it to the `decks` folder. It appears as a button on the home screen about a minute later. These files are public: anyone with the link can open them.
- **Direct link:** `https://itzgosho.github.io/board-presenter/?deck=lesson.pptx` opens `decks/lesson.pptx` straight away.

## While presenting

| To | Do this |
| --- | --- |
| Next slide | Tap the right side, swipe left, or press Page Down, Space or an arrow key |
| Previous slide | Tap the left side, swipe right, or press Page Up or an arrow key |
| Show the controls | Tap the middle of the screen |
| See all slides | Tap the slide counter in the controls |
| Black screen | Press B |

Presentation clickers work as keyboards, so they work here too.

## When a presentation does not work

The page keeps a log on the board: every file opened, each step, the exact error, and warnings about content it cannot show properly. To see it, go to the home screen and **tap the top-left corner five times quickly**. Take a photo of it. The log stays on that board and is not sent anywhere.

## Limits

- Animations and slide transitions do not play. Each slide appears complete.
- Old `.ppt` files are supported in a simpler way than `.pptx`. If one looks wrong, save it as `.pptx` in PowerPoint.
- The board's browser needs to be Chrome 80 (2020) or newer, or the equivalent.

## Changing the code

Edit files in `src`, then run `npm install` and `npm run build`. The built files in `app` are what the page uses, so commit them too.

PowerPoint rendering is done by [@extend-ai/react-pptx](https://github.com/extend-hq/react-pptx) (MIT).
