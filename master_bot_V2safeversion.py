import requests
import json
import openpyxl
import anthropic
import feedparser
import time
import os
import re
from datetime import datetime
from reddit_sentiment import get_reddit_signals, format_reddit_context

NEWS_API_KEY = "newsapihere"
ANTHROPIC_API_KEY = "yourapihere"

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TRADES_FILE = os.path.join(BASE_DIR, "Data_Logs", "shadow_trades.xlsx")
LOG_FILE = os.path.join(BASE_DIR, "Data_Logs", "master_log_v2.xlsx")
SIGNALS_FILE = os.path.join(BASE_DIR, "Data_Logs", "video_signals.txt")
PERFORMANCE_FILE = os.path.join(BASE_DIR, "Data_Logs", "performance_log.txt")

BANKROLL = 1000
MAX_BET_PCT = 0.05
MIN_EDGE_HIGH = 0.15
MIN_EDGE_MEDIUM = 0.20
SCAN_INTERVAL = 14400

client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

SOURCE_WEIGHTS = {
    "economist.com": 1.0,
    "ft.com": 1.0,
    "foreignaffairs.com": 1.0,
    "imf.org": 1.0,
    "reuters.com": 1.0,
    "politico.com": 0.8,
    "foreignpolicy.com": 0.8,
    "fivethirtyeight.com": 0.8,
    "warontherocks.com": 0.8,
    "csis.org": 0.8,
    "defenseone.com": 0.8,
    "aljazeera.com": 0.75,
    "thehill.com": 0.75,
    "marketwatch.com": 0.75,
    "coindesk.com": 0.7,
    "blockworks.co": 0.7,
    "theblock.co": 0.7,
    "bitcoinmagazine.com": 0.7,
    "decrypt.co": 0.7,
    "cointelegraph.com": 0.7,
    "realclearpolitics.com": 0.65,
    "tabletmag.com": 0.6,
    "longwarjournal.org": 0.6,
    "consortiumnews.com": 0.5,
    "zerohedge.com": 0.4,
    "off-guardian.org": 0.3,
}

RSS_FEEDS = {
    "crypto": [
        ("https://bitcoinmagazine.com/.rss/full/", "bitcoinmagazine.com"),
        ("https://blockworks.co/feed/", "blockworks.co"),
        ("https://theblock.co/rss.xml", "theblock.co"),
        ("https://www.zerohedge.com/crypto.xml", "zerohedge.com"),
        ("https://decrypt.co/feed", "decrypt.co"),
        ("https://coindesk.com/arc/outboundfeeds/rss/", "coindesk.com"),
        ("https://cointelegraph.com/rss", "cointelegraph.com"),
    ],
    "politics": [
        ("https://www.politico.com/rss/politics08.xml", "politico.com"),
        ("https://www.realclearpolitics.com/index.xml", "realclearpolitics.com"),
        ("https://www.thehill.com/rss/syndicator/19110", "thehill.com"),
        ("https://fivethirtyeight.com/politics/feed/", "fivethirtyeight.com"),
        ("https://www.tabletmag.com/feed", "tabletmag.com"),
        ("https://feeds.bbci.co.uk/news/politics/rss.xml", "bbc.co.uk"),
    ],
    "economics": [
        ("https://www.ft.com/?format=rss", "ft.com"),
        ("https://www.economist.com/finance-and-economics/rss.xml", "economist.com"),
        ("https://feeds.marketwatch.com/marketwatch/topstories/", "marketwatch.com"),
        ("https://www.imf.org/en/News/RSS", "imf.org"),
        ("https://www.zerohedge.com/fullrss2.xml", "zerohedge.com"),
        ("https://feeds.bbci.co.uk/news/business/rss.xml", "bbc.co.uk"),
    ],
    "geopolitics": [
        ("https://www.foreignaffairs.com/rss.xml", "foreignaffairs.com"),
        ("https://www.foreignpolicy.com/feed/", "foreignpolicy.com"),
        ("https://warontherocks.com/feed/", "warontherocks.com"),
        ("https://www.csis.org/rss", "csis.org"),
        ("https://www.longwarjournal.org/feed", "longwarjournal.org"),
        ("https://www.reuters.com/world/rss", "reuters.com"),
        ("https://www.aljazeera.com/xml/rss/all.xml", "aljazeera.com"),
        ("https://www.defenseone.com/rss/all/", "defenseone.com"),
    ]
}

NITTER_FEEDS = [
    ("https://nitter.net/EmperorBTC/rss", "EmperorBTC", 0.8),
    ("https://nitter.net/WatcherGuru/rss", "WatcherGuru", 0.75),
    ("https://nitter.net/federalreserve/rss", "federalreserve", 1.0),
    ("https://nitter.net/CryptoCred/rss", "CryptoCred", 0.85),
    ("https://nitter.net/salomondrin/rss", "salomondrin", 0.75),
    ("https://nitter.net/RealCandaceO/rss", "RealCandaceO", 0.6),
]

CAT_KEYWORDS = {
    "crypto": [
        "crypto", "bitcoin", "btc", "eth", "ethereum", "blockchain",
        "defi", "token", "whale", "liquidation", "liquidated", "bull run",
        "bullish", "bearish", "bear market", "altcoin", "altcoins",
        "shitcoin", "rug pull", "pump", "dump", "moon", "hold", "hodl",
        "mining", "halving", "web3", "solana", "nft", "stablecoin", "xrp",
    "ripple", "cardano", "ada", "dogecoin", "doge", "bnb", "binance", 
    "coinbase", "kraken", "exchange", "memecoin", "meme coin", "futures",
    "options", "short squeeze", "long squeeze", "open interest",
    "dominance", "market cap", "ath", "all time high", "correction", 
    "consolidation", "breakout", "resistance", "support", "100k", "150k",
    "200k", "spot etf", "etf", "institutional", "blackrock", "microstrategy"
    ],
    "politics": [
        "president", "congress", "senate", "election", "trump", "democrat",
        "republican", "vote", "political", "administration", "white house",
        "policy", "campaign", "lobby", "bill", "legislation", "supreme court",
        "governor", "senator", "democracy", "authoritarian", "corruption",
        "scandal", "impeachment", "censorship", "border", "immigration",
        "civil rights", "surveillance", "deep state", "freedom"
    ],
    "economics": [
        "fed", "rate", "inflation", "gdp", "recession", "market", "stock",
        "economy", "dollar", "interest rates", "rate hike", "rate cut",
        "quantitative easing", "money printing", "debt", "national debt",
        "bond market", "yield", "treasury", "liquidity", "credit",
        "consumer spending", "housing market", "real estate", "unemployment",
        "job market", "supply chain", "oil prices", "energy prices",
        "currency", "forex", "devaluation", "stimulus", "bank collapse",
        "banking crisis", "financial crisis"
    ],
    "geopolitics": [
        "war", "ceasefire", "russia", "ukraine", "iran", "israel",
        "china", "taiwan", "nato", "sanction", "military", "troops",
        "invasion", "conflict", "missile", "nuclear", "arms race",
        "military aid", "defense", "alliance", "proxy war", "territory",
        "border dispute", "occupation", "airstrike", "drone strike",
        "militia", "regime", "coup", "intelligence", "espionage",
        "diplomatic", "peace talks", "tension", "trade war"
    ]
}

EXCLUDE_KEYWORDS = [
    "nba", "nfl", "mlb", "nhl", "ncaa", "fifa", "uefa",
    "basketball", "football", "hockey", "soccer", "tennis",
    "golf", "ufc", "mma", "boxing", "cricket", "rugby",
    "match", "game 1", "game 2", "game 3",
    "playoff", "playoffs", "final", "finals",
    "quarterfinal", "semifinal", "championship", "tournament",
    "round of 16", "round of 32", "leg 1", "leg 2",
    "super bowl", "world series", "stanley cup", "march madness",
    "olympics", "olympic games", "all-star", "draft", "combine",
    "lakers", "celtics", "warriors", "knicks", "nets",
    "cowboys", "patriots", "eagles", "packers",
    "yankees", "dodgers", "mets", "red sox",
    "rangers", "islanders", "devils", "bruins",
    "oilers", "flames", "canadiens",
    "bulldogs", "wolverines", "razorbacks", "bison",
    "crimson tide", "longhorns", "wildcats",
    "jayhawks", "spartans", "tar heels",
    "saint louis", "st louis", "green bay",
    "real madrid", "barcelona", "manchester united",
    "man city", "arsenal", "chelsea", "liverpool",
    "psg", "bayern", "juventus", "ac milan",
    "fight night", "main event", "undercard",
    "knockout", "tko", "submission",
    "formula 1", "f1", "nascar", "grand prix",
    "season opener", "home game", "away game",
    "roster", "injury report", "tip-off", "kickoff"
]

PRIORITY_KEYWORDS = [
    "war", "ceasefire", "trade war", "sanctions", "military",
    "invasion", "nuclear", "fed", "rate", "inflation", "election",
    "bitcoin", "crypto", "btc", "eth", "gdp", "recession",
    "russia", "ukraine", "iran", "israel", "china", "taiwan",
    "trump", "congress", "senate", "president", "policy"
]

import re

def is_sports_market(question):
    text = question.lower()
    
    has_sports_keyword = any(k in text for k in EXCLUDE_KEYWORDS)
    
    vs_pattern = bool(re.search(r'\b\w+\s+vs\.?\s+\w+\b', text))
    
    score_pattern = bool(re.search(r'\d+-\d+', text))
    
    words = question.split()
    caps_count = sum(1 for w in words if w[0].isupper() and len(w) > 2) if words else 0
    two_caps_teams = caps_count >= 4 and vs_pattern
    
    sports_signal = has_sports_keyword or score_pattern or two_caps_teams
    
    has_priority = any(k in text for k in PRIORITY_KEYWORDS)
    
    if sports_signal and not has_priority:
        return True
    
    return False

def get_markets_by_category(category, limit=20):
    url = "https://gamma-api.polymarket.com/markets"
    params = {
        "closed": "false",
        "limit": limit * 4,
        "order": "volume24hr",
        "ascending": "false"
    }
    try:
        response = requests.get(url, params=params, timeout=10)
        data = response.json()
        keywords = CAT_KEYWORDS.get(category, [])
        filtered = []

        for market in data:
            if not market.get("active") or not market.get("acceptingOrders"):
                continue
            question_lower = market.get("question", "").lower()
            is_relevant = any(k in question_lower for k in keywords)
            is_sports = is_sports_market(market.get("question", ""))
            if is_relevant and not is_sports:
                if market.get("volume24hr", 0) > 50:
                    filtered.append(market)
            if len(filtered) >= limit:
                break

        return filtered
    except Exception as e:
        print("Error fetching markets: " + str(e))
        return []

def get_rss_headlines(category, max_headlines=15):
    headlines_with_weights = []
    feeds = RSS_FEEDS.get(category, [])

    for feed_url, source_domain in feeds:
        weight = SOURCE_WEIGHTS.get(source_domain, 0.5)
        try:
            feed = feedparser.parse(feed_url)
            for entry in feed.entries[:4]:
                title = entry.get("title", "")
                if title:
                    headlines_with_weights.append((title, weight, source_domain))
        except:
            continue

    headlines_with_weights.sort(key=lambda x: x[1], reverse=True)
    return headlines_with_weights[:max_headlines]

def get_nitter_signals():
    signals = []
    for feed_url, account, weight in NITTER_FEEDS:
        try:
            feed = feedparser.parse(feed_url)
            for entry in feed.entries[:3]:
                title = entry.get("title", "")
                if title:
                    signals.append((account, title, weight))
        except:
            continue
    return signals

def get_video_signals():
    if not os.path.exists(SIGNALS_FILE):
        return ""
    try:
        with open(SIGNALS_FILE, "r", encoding="utf-8") as f:
            content = f.read()
        return content[-2000:] if len(content) > 2000 else content
    except:
        return ""

def build_context(headlines_with_weights, nitter_signals, video_signals, category):
    context = "NEWS HEADLINES (sorted by source reliability):\n"
    for title, weight, source in headlines_with_weights:
        reliability = "HIGH" if weight >= 0.8 else "MEDIUM" if weight >= 0.6 else "LOW"
        context += "- [" + reliability + " | " + source + "] " + title + "\n"

    if nitter_signals:
        context += "\nANALYST SIGNALS FROM X:\n"
        for account, post, weight in nitter_signals[:5]:
            context += "- @" + account + ": " + post + "\n"

    if video_signals:
        context += "\nYOUTUBE ANALYST SIGNALS:\n"
        context += video_signals[:800]

    return context

def ask_claude(question, yes_price, context, category):
    prompt = """You are FerBot, an expert prediction market analyst specializing in """ + category + """.

Market: """ + question + """
Current YES price: """ + str(yes_price) + """ (market implies """ + str(round(yes_price*100)) + """% probability)

CONTEXT AND SIGNALS:
""" + context + """

Instructions:
- Weight HIGH reliability sources more heavily
- Be skeptical of LOW reliability sources
- Consider base rates for this type of event
- Only recommend BET if you have genuine conviction
- Consider that markets with many smart traders are hard to beat

Reply in this exact format only:
SENTIMENT: [BULLISH/BEARISH/NEUTRAL]
ESTIMATED_PROBABILITY: [0 to 1]
EDGE: [ESTIMATED_PROBABILITY minus """ + str(yes_price) + """]
REASONING: [two sentences max]
RECOMMENDATION: [BET YES / BET NO / SKIP]
CONFIDENCE: [HIGH/MEDIUM/LOW]"""

    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=350,
        messages=[{"role": "user", "content": prompt}]
    )
    return message.content[0].text

def parse_response(response):
    result = {}
    for line in response.strip().split("\n"):
        if "SENTIMENT:" in line:
            result["sentiment"] = line.split("SENTIMENT:")[1].strip()
        elif "ESTIMATED_PROBABILITY:" in line:
            try:
                result["probability"] = float(line.split("ESTIMATED_PROBABILITY:")[1].strip())
            except:
                result["probability"] = 0
        elif "EDGE:" in line:
            try:
                result["edge"] = float(line.split("EDGE:")[1].strip())
            except:
                result["edge"] = 0
        elif "REASONING:" in line:
            result["reasoning"] = line.split("REASONING:")[1].strip()
        elif "RECOMMENDATION:" in line:
            result["recommendation"] = line.split("RECOMMENDATION:")[1].strip()
        elif "CONFIDENCE:" in line:
            result["confidence"] = line.split("CONFIDENCE:")[1].strip()
    return result

def kelly_bet(edge, entry_price):
    if edge <= 0:
        return 0
    kelly = edge / (1 - entry_price)
    fractional_kelly = kelly * 0.25
    max_bet = BANKROLL * MAX_BET_PCT
    return round(min(BANKROLL * fractional_kelly, max_bet), 2)

def load_or_create_workbook(filepath, headers):
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    if os.path.exists(filepath):
        return openpyxl.load_workbook(filepath)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    wb.save(filepath)
    return wb

def log_trade(question, direction, entry_price, edge,
              bet_size, sentiment, reasoning, confidence, volume):
    wb = load_or_create_workbook(TRADES_FILE, [
        "Timestamp", "Market", "Direction", "Entry Price",
        "Edge", "Bet Size", "Sentiment", "Confidence",
        "Reasoning", "Status", "Exit Price", "P&L", "24hr Volume"
    ])
    ws = wb.active
    ws.append([
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        question, direction, entry_price,
        edge, bet_size, sentiment, confidence,
        reasoning, "OPEN", "", "", volume
    ])
    wb.save(TRADES_FILE)

def log_analysis(question, category, yes_price, parsed, volume):
    wb = load_or_create_workbook(LOG_FILE, [
        "Timestamp", "Category", "Market", "Yes Price",
        "Sentiment", "Est. Probability", "Edge",
        "Recommendation", "Confidence", "Reasoning", "24hr Volume"
    ])
    ws = wb.active
    ws.append([
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        category, question, yes_price,
        parsed.get("sentiment", ""),
        parsed.get("probability", 0),
        parsed.get("edge", 0),
        parsed.get("recommendation", ""),
        parsed.get("confidence", ""),
        parsed.get("reasoning", ""),
        volume
    ])
    wb.save(LOG_FILE)

def scan():
    print("=" * 55)
    print("FerBot v2 - " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    print("Bankroll: $" + str(BANKROLL) + " | Min edge HIGH: " + str(int(MIN_EDGE_HIGH*100)) + "% | MEDIUM: " + str(int(MIN_EDGE_MEDIUM*100)) + "%")
    print("=" * 55)
    print("")

    video_signals = get_video_signals()
    if video_signals:
        print("YouTube signals loaded")

    nitter_signals = get_nitter_signals()
    if nitter_signals:
        print("Nitter signals loaded: " + str(len(nitter_signals)) + " posts")
    print("Loading Reddit signals...")
    reddit_cache = {}
    for category in CAT_KEYWORDS:
        reddit_cache[category] = get_reddit_signals(
            category,
            CAT_KEYWORDS[category],
            max_posts=20
        )
    print("Reddit loaded for all categories")

    print("")

    total_analyzed = 0
    total_trades = 0
    total_wagered = 0

    for category in CAT_KEYWORDS:
        print("--- " + category.upper() + " ---")

        markets = get_markets_by_category(category, limit=20)
        headlines = get_rss_headlines(category)

        print("Markets: " + str(len(markets)) +
              " | Headlines: " + str(len(headlines)))
        print("")

        reddit_posts = reddit_cache.get(category, [])
        reddit_context = format_reddit_context(reddit_posts)
        context = build_context(headlines, nitter_signals, video_signals, category)
        context += "\n" + reddit_context

        for market in markets:
            question = market["question"]
            volume_24hr = round(market.get("volume24hr", 0), 2)

            try:
                outcomes = json.loads(market["outcomes"])
                prices = json.loads(market["outcomePrices"])
                yes_index = outcomes.index("Yes") if "Yes" in outcomes else 0
                yes_price = float(prices[yes_index])
            except:
                continue

            print("Analyzing: " + question[:65])

            analysis_text = ask_claude(question, yes_price, context, category)
            parsed = parse_response(analysis_text)

            edge = parsed.get("edge", 0)
            recommendation = parsed.get("recommendation", "SKIP")
            confidence = parsed.get("confidence", "LOW")

            log_analysis(question, category, yes_price, parsed, volume_24hr)
            total_analyzed += 1

            min_edge_required = MIN_EDGE_HIGH if confidence == "HIGH" else MIN_EDGE_MEDIUM
            if (abs(edge) >= min_edge_required and
                    "BET" in recommendation and
                    confidence != "LOW"):

                direction = "BET YES" if "YES" in recommendation else "BET NO"
                entry_price = yes_price if "YES" in direction else 1 - yes_price
                bet_size = kelly_bet(abs(edge), entry_price)

                if bet_size > 0:
                    log_trade(question, direction, entry_price,
                              edge, bet_size,
                              parsed.get("sentiment", ""),
                              parsed.get("reasoning", ""),
                              confidence, volume_24hr)
                    total_trades += 1
                    total_wagered += bet_size
                    print("TRADE: " + direction +
                          " | $" + str(bet_size) +
                          " | Edge: " + str(edge) +
                          " | " + confidence)
                else:
                    print("Signal found but bet too small")
            else:
                print("Skip | Edge: " + str(round(edge, 3)) +
                      " | " + confidence)

            print("")
            time.sleep(1)

    print("=" * 55)
    print("SCAN COMPLETE")
    print("Analyzed: " + str(total_analyzed))
    print("Trades: " + str(total_trades))
    print("Wagered: $" + str(round(total_wagered, 2)))
    print("Next scan in 4 hours")
    print("=" * 55)
    print("")

    with open(PERFORMANCE_FILE, "a") as f:
        f.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " | ")
        f.write("Analyzed: " + str(total_analyzed) + " | ")
        f.write("Trades: " + str(total_trades) + " | ")
        f.write("Wagered: $" + str(round(total_wagered, 2)) + "\n")

print("FERBOT V2 ACTIVE")
print("Categories: Crypto, Politics, Economics, Geopolitics")
print("Markets per category: 20")
print("Scan interval: every 4 hours")
print("Min edge: 20% | Confidence: MEDIUM or HIGH only")
print("Press CTRL+C to stop")
print("")

while True:
    scan()
    time.sleep(SCAN_INTERVAL)

