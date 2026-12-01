import re
from typing import Dict, List, Tuple

STOP_WORDS = {
    'the', 'and', 'for', 'with', 'this', 'that', 'you', 'your', 'have', 'from', 'will',
    'into', 'our', 'are', 'was', 'were', 'been', 'be', 'can', 'could', 'should', 'would',
    'not', 'but', 'or', 'if', 'then', 'than', 'their', 'they', 'them', 'his', 'her', 'she',
    'he', 'it', 'is', 'as', 'an', 'on', 'in', 'at', 'to', 'of', 'a', 'by', 'we', 'i', 'me',
    'my', 'mine', 'us', 'do', 'did', 'does', 'all', 'some', 'any'
}

SECTION_HINTS = {
    'summary': ['summary', 'profile', 'about'],
    'skills': ['skills', 'technologies', 'tools', 'competencies'],
    'experience': ['experience', 'work', 'employment', 'career'],
    'education': ['education', 'degree', 'university', 'college'],
    'achievements': ['achievements', 'projects', 'certifications', 'awards']
}

ROLE_KEYWORD_WEIGHTS: Dict[str, Dict[str, float]] = {
    'software engineer': {
        'python': 1.8, 'sql': 1.6, 'api': 1.6, 'flask': 1.7, 'django': 1.6, 'docker': 1.5,
        'developer': 1.4, 'backend': 1.5, 'database': 1.4, 'data': 1.3, 'analysis': 1.3
    },
    'data analyst': {
        'data': 1.8, 'analysis': 1.8, 'sql': 1.7, 'excel': 1.6, 'python': 1.5, 'tableau': 1.6,
        'dashboard': 1.5, 'reporting': 1.5, 'analytics': 1.6
    },
    'data scientist': {
        'python': 1.8, 'machine': 1.7, 'learning': 1.7, 'sql': 1.6, 'data': 1.7, 'analysis': 1.6,
        'modeling': 1.6, 'statistics': 1.5, 'ai': 1.6
    },
    'developer': {
        'python': 1.6, 'javascript': 1.5, 'react': 1.5, 'api': 1.5, 'sql': 1.4, 'github': 1.3,
        'developer': 1.4, 'software': 1.3, 'backend': 1.4
    },
    'default': {
        'experience': 1.2, 'skills': 1.1, 'team': 1.1, 'project': 1.1
    }
}


def normalize_text(text: str) -> str:
    text = text.lower()
    text = re.sub(r'[^a-z0-9\s]', ' ', text)
    return re.sub(r'\s+', ' ', text).strip()


def tokenize(text: str) -> List[str]:
    cleaned = normalize_text(text)
    return [word for word in cleaned.split() if len(word) > 2 and word not in STOP_WORDS]


def _detect_role(job_description: str) -> str:
    jd = normalize_text(job_description)
    for role in ROLE_KEYWORD_WEIGHTS:
        if role != 'default' and any(keyword in jd for keyword in role.split()):
            return role
    return 'default'


def _weighted_keywords(job_description: str) -> Dict[str, float]:
    tokens = tokenize(job_description)
    if not tokens:
        return {}

    role = _detect_role(job_description)
    weights = ROLE_KEYWORD_WEIGHTS.get(role, ROLE_KEYWORD_WEIGHTS['default']).copy()

    for token in tokens:
        weights.setdefault(token, 1.0)
        if token in {'experience', 'skills', 'team', 'project', 'backend', 'frontend'}:
            weights[token] = max(weights.get(token, 1.0), 1.2)
        elif token in {'python', 'sql', 'api', 'apis', 'flask', 'django', 'java', 'javascript', 'react', 'aws', 'docker', 'data', 'analysis', 'machine', 'learning', 'ai'}:
            weights[token] = max(weights.get(token, 1.0), 1.5)

    return weights


def calculate_score(resume_text: str, job_description: str) -> Tuple[int, List[str], List[str], List[str]]:
    resume_text_lower = resume_text.lower()
    resume_tokens = set(tokenize(resume_text))
    jd_tokens = set(tokenize(job_description))

    if not jd_tokens:
        return 0, [], [], []

    weights = _weighted_keywords(job_description)
    matched = sorted(token for token in jd_tokens if token in resume_tokens)
    missing = sorted(token for token in jd_tokens if token not in resume_tokens)

    keyword_score = 0.0
    for token in matched:
        keyword_score += weights.get(token, 1.0)

    total_weight = sum(weights.get(token, 1.0) for token in jd_tokens)
    keyword_percentage = round((keyword_score / total_weight) * 100) if total_weight else 0

    section_score = 0
    for section, hints in SECTION_HINTS.items():
        if any(hint in resume_text_lower for hint in hints):
            section_score += 20

    section_percentage = round((section_score / 100) * 100)

    structure_score = 0
    if 'skills' in resume_text_lower:
        structure_score += 25
    if any(term in resume_text_lower for term in ['experience', 'work', 'employment']):
        structure_score += 25
    if any(term in resume_text_lower for term in ['education', 'degree', 'university', 'college']):
        structure_score += 25
    if any(term in resume_text_lower for term in ['achievement', 'project', 'certification', 'award']):
        structure_score += 25

    score = round((keyword_percentage * 0.7) + (section_percentage * 0.2) + (structure_score * 0.1))
    score = max(0, min(100, score))

    recommendations: List[str] = []
    if missing:
        recommendations.append('Add the missing keywords naturally into your experience, skills, and summary sections.')
    if not any(term in resume_text_lower for term in ['experience', 'work', 'employment']):
        recommendations.append('Include a clear experience section with measurable achievements.')
    if 'skills' not in resume_text_lower:
        recommendations.append('Add a dedicated skills section to improve ATS parsing.')
    if not recommendations:
        recommendations.append('Your resume already looks ATS-friendly. Keep using clear section headings.')

    return score, matched, missing, recommendations
