# Sky Log

Phone web app for collecting sky and skyline photos for a Kathmandu Valley
air-quality (PM2.5) dataset.

- Live viewfinder on the 1x main lens; photos saved as lossless PNG (or JPEG)
- Logs time (UTC and Nepal), GPS, compass heading, tilt, site, direction,
  weather and farthest visible landmark with every photo
- Exposure / focus / white-balance lock where the browser allows it
  (Chrome on Android; iPhone Safari keeps them automatic)
- Offline queue; uploads to Google Drive + Sheets through a Google Apps
  Script backend (`backend/Code.gs`)

Hosted with GitHub Pages. Browsers cannot capture RAW/ProRAW; the PNG is the
uncompressed frame the camera delivers to the browser.
