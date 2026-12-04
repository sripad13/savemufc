// Builds news.json from the Sportzine RSS feed: the three newest posts,
// each with its author, date, short summary and og:image.
import {writeFileSync} from 'node:fs';

const FEED = 'https://thesportzine.com/feed';
const UA = {'user-agent': 'SportzineNewsBot/1.0 (+https://mufc.thesportzine.com)'};

const decode = s => s
  .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
  .replace(/&#8217;|&#8216;/g, "'").replace(/&#8220;|&#8221;/g, '"')
  .replace(/&#8211;|&#8212;/g, '–').replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
  .replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')
  .trim();
const tag = (x, t) => {
  const m = x.match(new RegExp(`<${t}(?:\\s[^>]*)?>([\\s\\S]*?)</${t}>`));
  return m ? decode(m[1]) : '';
};
const ogImage = html => {
  const m = html.match(/<meta[^>]+property=["']og:image["'][^>]*content=["']([^"']+)["']/i)
        || html.match(/<meta[^>]+content=["']([^"']+)["'][^>]*property=["']og:image["']/i);
  return m ? decode(m[1]) : '';
};

const xml = await (await fetch(FEED, {headers: UA})).text();
const items = [...xml.matchAll(/<item>([\s\S]*?)<\/item>/g)].map(m => m[1]).map(x => ({
  title: tag(x, 'title'),
  link: tag(x, 'link'),
  date: new Date(tag(x, 'pubDate')).toISOString(),
  author: tag(x, 'dc:creator'),
  summary: tag(x, 'description').replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').slice(0, 200),
})).filter(i => i.title && i.link && !isNaN(Date.parse(i.date)))
  .sort((a, b) => b.date.localeCompare(a.date))
  .slice(0, 3);

if (items.length < 3) {
  console.error(`Only ${items.length} items parsed; keeping the existing news.json`);
  process.exit(1);
}

for (const i of items) {
  try {
    i.image = ogImage(await (await fetch(i.link, {headers: UA})).text());
  } catch {
    i.image = '';
  }
}

writeFileSync('news.json', JSON.stringify({updated: new Date().toISOString(), items}, null, 2) + '\n');
console.log(items.map(i => `${i.date.slice(0, 10)}  ${i.title}`).join('\n'));
