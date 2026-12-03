# Aymen Ahmed - Portfolio

Personal portfolio site of Aymen Ahmed, a full-stack developer based in Egypt.

Live site: https://aymen.is-a.dev

## What it contains

- Hero, about, skills, selected case studies, more work and contact sections
- English and Arabic (right-to-left), switched in the page
- Project detail dialogs and a downloadable CV (`aymen-ahmed-cv.pdf`)

## Structure

```
index.html            page markup and metadata
css/style.css         styles
js/main.js            content data, language switching and rendering
images/               profile photo and case study covers (WebP)
aymen-ahmed-cv.pdf    CV
og-cover.png          social share image
robots.txt, sitemap.xml
```

## Tech

Plain HTML, CSS and JavaScript. No build step and no dependencies. Fonts come from Google Fonts and skill icons from the devicon CDN.

## Run locally

```
python3 -m http.server 8000
```

Then open http://localhost:8000.
