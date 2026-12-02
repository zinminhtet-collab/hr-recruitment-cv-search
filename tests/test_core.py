from candidate_matching import calculate_match
from cv_email_fetcher import walk_parts
from cv_search_engine import search_candidates


def test_calculate_match_counts_required_and_preferred_skills():
    candidate = {"skills": "Python, SQL"}
    requirements = {
        "required_skills": ["python", "java"],
        "preferred_skills": ["sql"],
    }

    result = calculate_match(candidate, requirements)

    assert result["match_percentage"] == 67
    assert result["required_skills_matched"] == 1
    assert result["preferred_skills_matched"] == 1


def test_search_candidates_scores_name_and_skills():
    records = [{"name": "Aung", "skills": "Python"}]

    result = search_candidates(records, "Python")

    assert len(result) == 1
    assert result.iloc[0]["keyword_score"] == 1


def test_walk_parts_handles_payload_without_parts():
    payload = {"mimeType": "application/pdf", "filename": "cv.pdf"}

    assert list(walk_parts(payload)) == [payload]
