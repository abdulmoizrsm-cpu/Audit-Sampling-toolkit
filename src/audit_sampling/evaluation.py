"""Evaluation of monetary unit sample results.

For each sampled item the auditor records the audited value.

* Items with book value >= sampling interval ("top stratum") carry their
  actual misstatement; nothing is projected.
* For smaller items the tainting is (book - audited) / book and the
  projected misstatement is tainting x sampling interval.

Upper misstatement limit (overstatements):

    UML = basic precision
        + sum of (tainting_i x interval x (UL(i) - UL(i-1)))   ranked by tainting
        + top stratum misstatements

    basic precision = UL(0) x interval
    UL(i) = Poisson upper limit factor for i errors at the chosen confidence

If UML <= tolerable misstatement, the sample supports the conclusion that
the population is not misstated by more than tolerable misstatement, at the
chosen confidence level. Understatements are reported but not added to the
overstatement limit; evaluate them separately under your methodology.
"""

from .planning import upper_limit_factor


def evaluate_mus(items, sampling_interval: float, confidence: float = 95,
                 tolerable: float = None, key_item_overstatement: float = 0.0) -> dict:
    """items: iterable of (item_id, book_value, audited_value).

    key_item_overstatement: actual overstatement found in key items tested
    100%. It is added to the upper misstatement limit before the conclusion.
    """
    if sampling_interval <= 0:
        raise ValueError("sampling interval must be positive")

    top_over = top_under = 0.0
    over_taints, under_rows = [], []
    rows = []
    for item_id, book, audited in items:
        book, audited = float(book), float(audited)
        diff = book - audited
        if book >= sampling_interval:
            kind = "Top stratum (actual)"
            tainting = None
            projected = diff
            if diff > 0:
                top_over += diff
            elif diff < 0:
                top_under += -diff
        else:
            kind = "Projected"
            tainting = diff / book if book else 0.0
            projected = tainting * sampling_interval
            if diff > 0:
                over_taints.append(tainting)
            elif diff < 0:
                under_rows.append(-projected)
        rows.append({"Item ID": item_id, "Book value": book, "Audited value": audited,
                     "Misstatement": diff, "Type": kind, "Tainting": tainting,
                     "Projected misstatement": projected})

    over_taints.sort(reverse=True)
    ul0 = upper_limit_factor(0, confidence)
    basic_precision = ul0 * sampling_interval

    steps = []
    prev = ul0
    allowance_total = 0.0
    for i, t in enumerate(over_taints, start=1):
        ul = upper_limit_factor(i, confidence)
        pm = t * sampling_interval
        contribution = pm * (ul - prev)
        steps.append({"Rank": i, "Tainting": t, "Projected misstatement": pm,
                      "UL factor": ul, "Increment": ul - prev,
                      "Contribution": contribution})
        allowance_total += contribution
        prev = ul

    projected_over = sum(t * sampling_interval for t in over_taints) + top_over
    uml_sample = basic_precision + allowance_total + top_over
    uml = uml_sample + key_item_overstatement

    result = {
        "confidence": confidence,
        "sampling_interval": sampling_interval,
        "errors_found": len(over_taints),
        "basic_precision": basic_precision,
        "projected_overstatement": projected_over,
        "incremental_allowance": allowance_total - sum(t * sampling_interval for t in over_taints),
        "top_stratum_overstatement": top_over,
        "upper_misstatement_limit_sample": uml_sample,
        "key_item_overstatement": key_item_overstatement,
        "upper_misstatement_limit": uml,
        "projected_understatement": sum(under_rows) + top_under,
        "items": rows,
        "steps": steps,
    }
    if tolerable is not None:
        result["tolerable_misstatement"] = tolerable
        result["conclusion"] = (
            "Accept: upper misstatement limit is within tolerable misstatement."
            if uml <= tolerable else
            "Do not accept: upper misstatement limit exceeds tolerable misstatement. "
            "Consider extending testing, proposing an adjustment, or other procedures.")
    return result
