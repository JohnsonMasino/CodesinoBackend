"""
Default news feeds, seeded into the NewsSource table the first time a fetch runs.
After that, manage them in the admin (Blog > News sources).
Each entry: (name, feed URL, category)
"""
DEFAULT_SOURCES = [
    # technology
    ("TechCrunch", "https://techcrunch.com/feed/", "tech"),
    ("The Verge", "https://www.theverge.com/rss/index.xml", "tech"),
    ("Ars Technica", "https://feeds.arstechnica.com/arstechnica/index", "tech"),
    ("BBC Technology", "https://feeds.bbci.co.uk/news/technology/rss.xml", "tech"),
    ("TechCabal", "https://techcabal.com/feed/", "tech"),
    # AI
    ("MIT Technology Review", "https://www.technologyreview.com/feed/", "ai"),
    # software development
    ("GitHub Blog", "https://github.blog/feed/", "software"),
    ("Stack Overflow Blog", "https://stackoverflow.blog/feed/", "software"),
    ("DEV Community", "https://dev.to/feed", "software"),
    # cybersecurity
    ("The Hacker News", "https://feeds.feedburner.com/TheHackersNews", "cybersecurity"),
    ("BleepingComputer", "https://www.bleepingcomputer.com/feed/", "cybersecurity"),
    # blockchain & crypto
    ("CoinDesk", "https://www.coindesk.com/arc/outboundfeeds/rss/", "blockchain"),
    ("Cointelegraph", "https://cointelegraph.com/rss", "blockchain"),
    ("Decrypt", "https://decrypt.co/feed", "blockchain"),
    # finance & stocks
    ("CNBC Finance", "https://www.cnbc.com/id/10000664/device/rss/rss.html", "finance"),
    ("BBC Business", "https://feeds.bbci.co.uk/news/business/rss.xml", "finance"),
    ("MarketWatch", "https://feeds.content.dowjones.io/public/rss/mw_topstories", "stocks"),
    ("CNBC Investing", "https://www.cnbc.com/id/15839069/device/rss/rss.html", "stocks"),
    # world & conflict
    ("BBC World", "https://feeds.bbci.co.uk/news/world/rss.xml", "world"),
    ("Al Jazeera", "https://www.aljazeera.com/xml/rss/all.xml", "world"),
    ("BBC Africa", "https://feeds.bbci.co.uk/news/world/africa/rss.xml", "world"),
]

# Optional GNews (needs GNEWS_API_KEY). One topic per run, rotating, so a free plan's daily limit is respected.
GNEWS_TOPICS = [
    ("blockchain", "blockchain OR bitcoin OR ethereum OR crypto"),
    ("stocks", '"stock market" OR Nasdaq OR "Wall Street"'),
    ("world", "war OR ceasefire OR conflict OR sanctions"),
    ("tech", "artificial intelligence OR software OR cybersecurity"),
    ("finance", 'economy OR inflation OR "interest rates" OR "central bank"'),
]