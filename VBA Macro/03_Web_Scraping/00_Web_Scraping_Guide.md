# Web Scraping with VBA — Start to End

Web scraping = macro opens a web page/API, reads data, writes to sheet.
Use for: exchange rates, weather, public tables, internal portals you have
permission for.

## Ethics and rules (professional)

- Check site Terms and `robots.txt` (site.com/robots.txt). Do not scrape
  sites that forbid it. Never bypass login/paywall/captcha.
- Be gentle: 1 request, wait, cache results. Do not hammer servers.
- Prefer official API if available (JSON API is cleaner than HTML).
- Never store passwords in code.

## Two tools

| Tool | Use |
|---|---|
| `MSXML2.XMLHTTP` / `WinHttp.WinHttpRequest.5.1` | Send GET/POST, get HTML/JSON text |
| `HTMLFile` (Microsoft HTML Object Library) | Parse HTML: tags, class, id, tables |

Late binding used here: no references needed. For IntelliSense tick
Tools > References: Microsoft HTML Object Library, Microsoft WinHTTP Services.

## Flow

1. Build URL. 2. Open GET request, set User-Agent header.
3. Send. 4. Check Status = 200. 5. Parse HTML/JSON.
6. Write to sheet. 7. Error handling + wait between pages.

## Key code pattern

```vba
Dim http As Object: Set http = CreateObject("MSXML2.XMLHTTP")
http.Open "GET", "https://example.com/page", False
http.setRequestHeader "User-Agent", "Mozilla/5.0"
http.Send
If http.Status = 200 Then Debug.Print http.responseText
```

Parse table:

```vba
Dim doc As Object: Set doc = CreateObject("HTMLFile")
doc.body.innerHTML = http.responseText
Dim tbl As Object: Set tbl = doc.getElementsByTagName("table")(0)
' tbl.Rows(r).Cells(c).innerText
```

Selectors: `getElementById("id")`, `getElementsByClassName("cls")`,
`getElementsByTagName("tr")`, `querySelector` (limited in HTMLFile).

## Pagination, cookies, POST, JSON

- Pagination: loop page=1,2,3… in URL until no rows / status <> 200.
- Cookies/session: WinHttp keeps cookies in same object instance;
  login POST first, then GET protected page with same object.
- POST: `http.Open "POST", url, False`, header
  `Content-Type: application/x-www-form-urlencoded`, Send "a=1&b=2".
- JSON API: GET returns JSON text; extract values (see module 11
  JsonGetValue) or import VBA-JSON library for full parsing.

## Troubleshooting

- 403 Forbidden: missing User-Agent, site blocks bots → stop, use API.
- Empty response: page needs JavaScript. VBA cannot run JS.
  Use site API (inspect Network tab in browser) or Power Query.
- Encoding issues: use `responseBody` + ADODB.Stream charset utf-8.
- Timeout: WinHttp `SetTimeouts 5000,5000,10000,10000`.

Full runnable code: `modWebScraping.bas`.
