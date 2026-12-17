# Board Presenter

A web page that opens PowerPoint files (`.pptx` and `.ppt`) and presents them full screen on a touch board. Files opened from the board or a USB stick are read in the browser and are not uploaded anywhere.

## Put it on GitHub Pages

1. Create a **public** repository on GitHub and add everything in this folder except `node_modules`.
2. In the repository, open **Settings > Pages**. Under **Build and deployment**, choose **Deploy from a branch**, then `main` and `/ (root)`, and save.
3. After a minute or two the page is at `https://YOUR-NAME.github.io/REPOSITORY/`. Open that on the board and bookmark it.

## Get a presentation onto the board

- **USB stick or downloaded file:** tap **Open a presentation** and choose it.
- **Through GitHub:** upload it to the `decks` folder. It appears as a button on the home screen about a minute later. These files are public: anyone with the link can open them.
- **Direct link:** `https://YOUR-NAME.github.io/REPOSITORY/?deck=lesson.pptx` opens `decks/lesson.pptx` straight away.

## While presenting

| To | Do this |
| --- | --- |
| Next slide | Tap the slide, swipe left, or press Page Down, Space or an arrow key |
| Previous slide | Swipe right, or press Page Up or an arrow key |
| Show the controls | Tap the bottom edge of the screen |
| See all slides | Tap the slide counter in the controls |
| Black screen | Press B |

Presentation clickers work as keyboards, so they work here too.

## Limits

- Animations and slide transitions do not play. Each slide appears complete.
- Old `.ppt` files are supported in a simpler way than `.pptx`. If one looks wrong, save it as `.pptx` in PowerPoint.
- The board's browser needs to be Chrome 80 (2020) or newer, or the equivalent.

## Changing the code

Edit files in `src`, then run `npm install` and `npm run build`. The built files in `app` are what the page uses, so commit them too.

PowerPoint rendering is done by [@extend-ai/react-pptx](https://github.com/extend-hq/react-pptx) (MIT).
