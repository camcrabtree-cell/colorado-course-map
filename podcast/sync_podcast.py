#!/usr/bin/env python3
"""Golfin' Colorado episode sync: public feeds -> cached episodes.json.

Sources (all public, no credentials):
  RSS (complete inventory, incl. audio-only): https://feed.podbean.com/camcrabtree/feed.xml
  YouTube (video availability, long-form uploads only, no Shorts): playlist UULFWRdi2mSJcG-ZldhLekcyug
  Spotify (per-episode listen links): ids from the public show page, titles from Spotify's oEmbed

Episodes come only from RSS. A video or Spotify link is attached only when its title matches the RSS
title exactly after normalisation, or when links-override.json names it for that RSS guid. Never by position.
If a source fails, the last successful data for that source is kept.

  python3 sync_podcast.py --out podcast/episodes.json [--fixtures DIR]
--fixtures (preview/Test Drive only) merges synthetic entries from DIR/test-feed.xml and DIR/test-youtube.json,
and honours DIR/simulate.json {"rss_fail": true, "youtube_fail": true}. Production runs never pass --fixtures.
"""
from __future__ import annotations
import argparse, html, json, re, subprocess, sys, unicodedata
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import urlparse
import xml.etree.ElementTree as ET

RSS_URL = 'https://feed.podbean.com/camcrabtree/feed.xml'
YT_FEED = 'https://www.youtube.com/feeds/videos.xml?playlist_id=UULFWRdi2mSJcG-ZldhLekcyug'
SPOTIFY_SHOW = 'https://open.spotify.com/show/5O9AEULL7YUp4nXdjw6Bvh'
NS = {'itunes': 'http://www.itunes.com/dtds/podcast-1.0.dtd', 'content': 'http://purl.org/rss/1.0/modules/content/',
      'atom': 'http://www.w3.org/2005/Atom', 'yt': 'http://www.youtube.com/xml/schemas/2015', 'media': 'http://search.yahoo.com/mrss/'}
ALLOWED_HOSTS = {  # what each URL field may point at
    'audio_url': ('podbean.com',), 'episode_page': ('podbean.com',), 'image': ('podbean.com', 'ytimg.com'),
}
UA = {'User-Agent': 'Mozilla/5.0 (EveryCourse podcast sync)'}


def fetch(url: str, timeout: int = 25) -> bytes:
    """curl, not urllib: it reports truncated transfers as errors and uses the system CA store."""
    r = subprocess.run(['curl', '-fsSL', '--retry', '2', '--max-time', str(timeout), '--max-filesize', '5000000',
                        '-A', UA['User-Agent'], url], capture_output=True)
    if r.returncode != 0:
        raise RuntimeError(f'fetch failed ({r.returncode}) for {urlparse(url).hostname}')
    return r.stdout


def norm(title: str) -> str:
    t = unicodedata.normalize('NFKD', html.unescape(title)).encode('ascii', 'ignore').decode().lower()
    return ' '.join(re.sub(r'[^a-z0-9$]+', ' ', t.replace('&', ' and ')).split())


def safe_url(u: str | None, field: str) -> str | None:
    if not u:
        return None
    p = urlparse(u.strip())
    if p.scheme != 'https' or not p.hostname:
        return None
    if not any(p.hostname == h or p.hostname.endswith('.' + h) for h in ALLOWED_HOSTS[field]):
        return None
    return u.strip()


def plain(text: str | None, limit: int = 260) -> str:
    """Untrusted HTML -> short plain text (no markup survives)."""
    t = re.sub(r'<(script|style)\b.*?</\1>', ' ', text or '', flags=re.S | re.I)
    t = html.unescape(re.sub(r'<[^>]+>', ' ', t))
    t = re.sub(r'\s+([.,!?;:])', r'\1', ' '.join(t.split()))
    if len(t) <= limit:
        return t
    cut = t[:limit]
    end = max(cut.rfind('. '), cut.rfind('? '), cut.rfind('! '))
    return cut[:end + 1] if end > 80 else cut.rsplit(' ', 1)[0] + '…'


def parse_rss(data: bytes) -> list[dict]:
    ch = ET.fromstring(data).find('channel')
    if ch is None:
        raise ValueError('no <channel>')
    show_img = ch.find('itunes:image', NS)
    show_img = show_img.get('href') if show_img is not None else None
    out = []
    for it in ch.findall('item'):
        guid, title = (it.findtext('guid') or '').strip(), (it.findtext('title') or '').strip()
        enc = it.find('enclosure')
        if not guid or not title or enc is None:
            continue
        img = it.find('itunes:image', NS)
        dur = (it.findtext('itunes:duration', namespaces=NS) or '').strip()
        secs = sum(int(x) * 60 ** i for i, x in enumerate(reversed(dur.split(':')))) if re.fullmatch(r'[\d:]+', dur) else None
        out.append({
            'key': guid[:200], 'title': plain(title, 200),
            'date': parsedate_to_datetime(it.findtext('pubDate')).astimezone(timezone.utc).isoformat(),
            'duration_sec': secs,
            'description': plain(it.findtext('itunes:summary', namespaces=NS) or it.findtext('description')),
            'image': safe_url(img.get('href') if img is not None else show_img, 'image'),
            'audio_url': safe_url(enc.get('url'), 'audio_url'),
            'episode_page': safe_url(it.findtext('link'), 'episode_page'),
        })
    if not out:
        raise ValueError('feed has no usable episodes')
    return out


def parse_youtube(data: bytes) -> list[dict]:
    root = ET.fromstring(data)
    vids = []
    for e in root.findall('atom:entry', NS):
        vid = (e.findtext('yt:videoId', namespaces=NS) or '').strip()
        if re.fullmatch(r'[\w-]{11}', vid):
            vids.append({'id': vid, 'title': e.findtext('atom:title', namespaces=NS) or ''})
    return vids


def spotify_episodes() -> list[dict]:
    page = fetch(SPOTIFY_SHOW).decode('utf-8', 'replace')
    out = []
    for eid in dict.fromkeys(re.findall(r'/episode/([A-Za-z0-9]{22})', page)):
        o = json.loads(fetch(f'https://open.spotify.com/oembed?url=https://open.spotify.com/episode/{eid}'))
        out.append({'id': eid, 'title': o.get('title', '')})
    return out


def build(prev: dict, fixtures: Path | None) -> tuple[dict, list[str]]:
    notes, sim = [], {}
    if fixtures and (fixtures / 'simulate.json').exists():
        sim = json.loads((fixtures / 'simulate.json').read_text())
    prev_eps = {e['key']: e for e in prev.get('episodes', [])}

    try:
        if sim.get('rss_fail'):
            raise RuntimeError('simulated RSS failure')
        eps = parse_rss(fetch(RSS_URL))
        if fixtures and (fixtures / 'test-feed.xml').exists():
            eps += [dict(e, synthetic=True) for e in parse_rss((fixtures / 'test-feed.xml').read_bytes())]
    except Exception as exc:  # keep the last good inventory
        notes.append(f'RSS unavailable ({exc}); kept last successful episode list')
        return prev, notes

    try:
        if sim.get('youtube_fail'):
            raise RuntimeError('simulated YouTube failure')
        vids = parse_youtube(fetch(YT_FEED))
        if fixtures and (fixtures / 'test-youtube.json').exists():
            vids += [v for v in json.loads((fixtures / 'test-youtube.json').read_text()) if re.fullmatch(r'[\w-]{11}', v.get('id', ''))]
        yt = {norm(v['title']): v['id'] for v in vids}
    except Exception as exc:
        notes.append(f'YouTube unavailable ({exc}); kept last known videos')
        yt = None
    try:
        sp = {norm(s['title']): s['id'] for s in spotify_episodes()}
    except Exception as exc:
        notes.append(f'Spotify unavailable ({exc}); kept last known Spotify links')
        sp = None

    override = {}
    ov = Path(__file__).with_name('links-override.json')
    if ov.exists():
        override = json.loads(ov.read_text())

    seen, final = set(), []
    for e in sorted(eps, key=lambda e: e['date'], reverse=True):
        if e['key'] in seen:
            continue
        seen.add(e['key'])
        old, o, n = prev_eps.get(e['key'], {}), override.get(e['key'], {}), norm(e['title'])
        e['youtube_id'] = o.get('youtube') or (yt.get(n) if yt is not None else old.get('youtube_id'))
        e['spotify_id'] = o.get('spotify') or (sp.get(n) if sp is not None else old.get('spotify_id'))
        if e['youtube_id'] and not re.fullmatch(r'[\w-]{11}', e['youtube_id']): e['youtube_id'] = None
        if e['spotify_id'] and not re.fullmatch(r'[A-Za-z0-9]{22}', e['spotify_id']): e['spotify_id'] = None
        final.append(e)
    return {'sources': {'rss': RSS_URL, 'youtube': YT_FEED, 'spotify': SPOTIFY_SHOW}, 'episodes': final}, notes


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--out', required=True, type=Path)
    ap.add_argument('--fixtures', type=Path)
    a = ap.parse_args()
    prev = json.loads(a.out.read_text()) if a.out.exists() else {}
    data, notes = build(prev, a.fixtures)
    for n in notes:
        print('WARN:', n)
    now = datetime.now(timezone.utc).isoformat(timespec='seconds')
    data = dict(data)
    changed = data.get('episodes') != prev.get('episodes')
    data['updated_at'] = now if changed or 'updated_at' not in prev else prev['updated_at']
    data['warnings'] = notes  # the file only changes when episodes or warnings change
    if not data.get('episodes'):
        print('STOP: no episode data at all; nothing written')
        return 1
    a.out.parent.mkdir(parents=True, exist_ok=True)
    a.out.write_text(json.dumps(data, indent=1, ensure_ascii=False) + '\n')
    print(f"OK: {len(data['episodes'])} episodes; newest: {data['episodes'][0]['title']}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
