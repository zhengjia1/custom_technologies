import base64


def csv_to_link(path, page=""):
    """page: "" (line), "combo/", "histogram/", "results/", "barchart/" or "barchart_adjust/"."""
    with open(path, "rb") as f:
        return "https://zhengjia.dev/graphite/" + page + "#data=" + base64.urlsafe_b64encode(f.read()).decode().rstrip("=")
