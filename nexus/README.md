# A.L.P.H.A Nexus

A Jarvis-style animated assistant interface. Installable as an app (PWA), works offline, no build step.

- Three animated core styles: Core, Wave, Sphere
- Customize accent color, speed, particle density, glow, assistant name, voice and scanlines
- Built-in commands (`help` lists them); voice input and spoken replies where the browser supports them

## Open laptop apps by voice (Windows)
1. Install Python 3 if you don't have it.
2. Double-click `Launch-Nexus.bat` and keep the black window open.
3. Click START, allow the microphone, then say "alpha, open WhatsApp".

Any app in your Start menu can be opened by its name. If WhatsApp, Instagram and a few other services aren't installed, the website opens. The hosted web version can only open websites.

## Install as an app
Open the live site in Chrome or Edge and choose **Install** in the address bar. On iPhone use Share, then **Add to Home Screen**.

## Run locally
`python -m http.server 8000`, then open http://localhost:8000
