"""Build LinkedIn Recruiter Boolean queries without collecting profile data."""


def _terms(value):
    if not value:
        return []
    result = []
    for item in value.replace("\n", ",").split(","):
        term = " ".join(item.replace('"', "").replace("(", " ").replace(")", " ").split())
        if term and term.casefold() not in {existing.casefold() for existing in result}:
            result.append(term)
    return result


def _quote(term):
    return f'"{term}"'


def build_linkedin_query(
    titles,
    required_skills="",
    preferred_skills="",
    exclude_terms="",
    public_open_to_work=False,
):
    """Build a Boolean keyword query and return it with normalized filter terms."""
    title_terms = _terms(titles)
    if not title_terms:
        raise ValueError("Add at least one job title.")

    required = _terms(required_skills)
    preferred = _terms(preferred_skills)
    excluded = _terms(exclude_terms)
    if public_open_to_work and "#OpenToWork".casefold() not in {
        term.casefold() for term in required
    }:
        required.append("#OpenToWork")

    parts = ["(" + " OR ".join(map(_quote, title_terms)) + ")"]
    if required:
        parts.append("(" + " AND ".join(map(_quote, required)) + ")")
    query = " AND ".join(parts)
    if excluded:
        query += " NOT (" + " OR ".join(map(_quote, excluded)) + ")"

    return {"query": query, "preferred_skills": preferred}
