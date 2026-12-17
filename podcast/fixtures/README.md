Preview-only test fixtures for the Golfin' Colorado episode sync. Only the podcast-preview branch has this folder,
and only the preview run passes --fixtures, so nothing here can reach production data.
- test-feed.xml      extra RSS <item>s (synthetic episodes)
- test-youtube.json  [{"id": "<11-char id>", "title": "<episode title>"}] synthetic video matches
- simulate.json      {"rss_fail": true} or {"youtube_fail": true} to simulate a feed outage
