import base64
import gzip as gz


def csv_to_link(path, page="", gzip=True, pack=False):
    """page: "" (line), "combo/", "histogram/", "results/", "multiresults/", "barchart/" or "barchart_adjust/".
    gzip=True gives a shorter #gzip= link; gzip=False a plain #data= link.
    pack=True gives the shortest, a #pack= link (Graphite's own format, see table_pack.py)."""
    with open(path, "rb") as f:
        data = f.read()
    kind = "pack" if pack else "gzip" if gzip else "data"
    if pack:
        import table_pack
        data = table_pack.pack(data)
    elif gzip:
        data = gz.compress(data, mtime=0)
    return ("https://zhengjia.dev/graphite/" + page + "#" + kind + "="
            + base64.urlsafe_b64encode(data).decode().rstrip("="))
