"""Fetch exact user-selected public HTTPS resources into a Sheets cache.

Never scan a workbook or accept redirects. Run again explicitly to refresh.
"""
import argparse
import os
from pathlib import Path
import tempfile
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener
from zipfile import ZipFile, ZIP_STORED

ITEM_LIMIT = 8 * 1024 * 1024
TOTAL_LIMIT = 32 * 1024 * 1024


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def validate(url):
    parsed = urlsplit(url)
    if (not url.startswith('https://') or not parsed.hostname or
            parsed.username is not None or parsed.password is not None or
            not url.isascii() or len(url) > 2048 or '#' in url or '\\' in url or
            any(ord(c) <= 32 or ord(c) >= 127 for c in url)):
        raise ValueError('Supply an encoded HTTPS URL without credentials or fragments')


def fetch(url):
    request = Request(url, headers={'Accept-Encoding': 'identity'})
    with build_opener(NoRedirect()).open(request, timeout=20) as response:
        if response.status != 200 or response.geturl() != url:
            raise ValueError('Expected a direct HTTP 200 response')
        return response.read(ITEM_LIMIT + 1)


def write_cache(path, urls, reader=fetch):
    if not 1 <= len(urls) <= 128 or len(urls) != len(set(urls)):
        raise ValueError('Supply 1 to 128 unique URLs')
    for url in urls:
        validate(url)
    if path.suffix != '.sheetscache':
        raise ValueError('Choose a .sheetscache output file')
    fd, tmp = tempfile.mkstemp(dir=path.parent)
    try:
        with os.fdopen(fd, 'wb') as output, ZipFile(output, 'w', ZIP_STORED) as cache:
            cache.writestr('urls.txt', '\n'.join(urls))
            total = 0
            for i, url in enumerate(urls):
                body = reader(url)
                total += len(body)
                if len(body) > ITEM_LIMIT or total > TOTAL_LIMIT:
                    raise ValueError('Limit of 8 MiB per resource and 32 MiB per cache')
                cache.writestr(f'{i}.bin', body)
        os.replace(tmp, path)
    finally:
        Path(tmp).unlink(missing_ok=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    parser.add_argument('urls', nargs='+')
    args = parser.parse_args()
    write_cache(args.output, args.urls)
    print(f'Cached {len(args.urls)} resource(s) in {args.output}')
