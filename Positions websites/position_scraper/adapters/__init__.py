"""Adapter registry: the 'adapter' field in sources.yaml selects one of these classes."""
from .apis import Jobbnorge, JobTech
from .euraxess import Euraxess
from .feeds import HtmlCss, LinkOnly, Rss
from .jsonld_sites import JsonLdListing, SitemapJsonLd
from .xml_feeds import XmlJobs

ADAPTERS = {cls.kind: cls for cls in (Euraxess, JsonLdListing, SitemapJsonLd, Rss, HtmlCss,
                                      Jobbnorge, JobTech, XmlJobs, LinkOnly)}
