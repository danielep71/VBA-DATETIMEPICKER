# 🎨 Assets

`assets/` holds the repository's images: the screenshots and artwork used by
`README.md` and the GitHub Pages landing page (`index.html`), and the social
preview.

## Social preview

[`social-preview.png`](social-preview.png) is the image GitHub shows when the
repository is shared, and the `og:image` of the landing page. It is rendered at
GitHub's recommended 1280×640 from the editable
[`social-preview.svg`](social-preview.svg). Change the SVG, then regenerate the
PNG; never edit the PNG alone.

The SVG uses two fonts, both under the SIL Open Font License and available from
Google Fonts: **Oswald Bold** for the title and **Inter** for the other text.
Install both before rendering; without them the browser substitutes other fonts
and the PNG changes.

Render with headless Chrome, Edge or Chromium from the repository root:

```text
chrome --headless --hide-scrollbars --force-device-scale-factor=1 --window-size=1280,640 --screenshot=assets/social-preview.png assets/social-preview.svg
```

On Windows, call the browser by its full path, for example
`"C:\Program Files\Google\Chrome\Application\chrome.exe"`, and pass absolute
paths for both files. Check that the result is 1280×640 and under GitHub's
1 MB limit, then upload it in **Settings → General → Social preview**. GitHub
offers no API for that step.

## In-grid icon

[`DP_GridIcon_64.png`](DP_GridIcon_64.png) is the reference image of the icon
the picker places beside the selected cell. The VBA carries it as an embedded
Base64 payload that matches this file pixel for pixel. The Ribbon icons in
`src/ribbon/images/` are drawn from it by `tools/build_ribbon_icons.py`: Show
Picker is this image, and Reset is this image with a badge
([#238](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/238),
[#247](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/247)). After changing it, rewrite the
Ribbon icons with that script.

Keep assets free of personal or confidential information, and update every
reference when an asset moves.
