import base64
import gzip as gz


def csv_to_link(path, page="", gzip=True):
    """page: "" (line), "combo/", "histogram/", "results/", "multiresults/", "barchart/" or "barchart_adjust/".
    gzip=True gives a shorter #gzip= link; gzip=False a plain #data= link."""
    with open(path, "rb") as f:
        data = gz.compress(f.read(), mtime=0) if gzip else f.read()
    return ("https://zhengjia.dev/graphite/" + page + ("#gzip=" if gzip else "#data=")
            + base64.urlsafe_b64encode(data).decode().rstrip("="))
