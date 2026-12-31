import base64
import gzip as gz

import table_pack
import table_pack2


def csv_to_link(path, page="", gzip=None):
    """page: "" (line), "combo/", "histogram/", "results/", "multiresults/", "barchart/" or "barchart_adjust/".
    Gives the shortest link: #p2= (Graphite's own format, see table_pack2.py), or #pack= or #gzip= if the
    table is too big for that. gzip=True always gives a #gzip= link; gzip=False a plain #data= link."""
    with open(path, "rb") as f:
        data = f.read()

    def link(kind, packed):
        if isinstance(packed, bytes):
            packed = base64.urlsafe_b64encode(packed).decode().rstrip("=")
        return "https://zhengjia.dev/graphite/" + page + "#" + kind + "=" + packed

    if gzip is False:
        return link("data", data)
    links = [link("gzip", gz.compress(data, mtime=0))]
    if gzip is None:
        for kind, pack in ("p2", table_pack2.pack2), ("pack", table_pack.pack):
            try:
                links.append(link(kind, pack(data)))
                break
            except ValueError:  # too big
                pass
    return min(links, key=len)
