"""Tests for local label-based extraction across forms and resume formats."""

from src.extractor.local_extractor import extract_applicant_locally

SAMPLE = """
APPLICATION FORM

Applicant Name: Priya Sharma
Father's Name: Ramesh Sharma
Caste: OBC
Date of Birth: 12/05/1998
Address: 12 MG Road
Pune Maharashtra 411001
Phone Number: 9876543210

Educational Qualification
10th | CBSE | 88%
12th | CBSE | 91%
B.Sc | Pune University | 75%

Technical Qualification
Diploma | MSBTE | IoT Project | None

Work Experience
Acme Corp | Analyst | 2 years | Reporting
"""


def test_extract_identity_fields() -> None:
    applicant = extract_applicant_locally(SAMPLE)
    assert applicant.applicant_name == "Priya Sharma"
    assert applicant.fathers_name == "Ramesh Sharma"
    assert applicant.caste == "OBC"
    assert applicant.date_of_birth == "12/05/1998"
    assert applicant.phone_number == "9876543210"
    assert applicant.address is not None
    assert "Pune" in applicant.address


def test_extract_education_rows() -> None:
    applicant = extract_applicant_locally(SAMPLE)
    assert len(applicant.education) >= 2
    assert applicant.education[0].class_name is not None
    assert "CBSE" in (applicant.education[0].board_or_university or "")


def test_extract_technical_and_experience() -> None:
    applicant = extract_applicant_locally(SAMPLE)
    assert len(applicant.technical_qualifications) >= 1
    assert applicant.technical_qualifications[0].qualification_type == "Diploma"
    assert len(applicant.experiences) >= 1
    assert applicant.experiences[0].organization == "Acme Corp"


def test_missing_fields_stay_none() -> None:
    applicant = extract_applicant_locally("Random text with no labels")
    assert applicant.applicant_name is None
    assert applicant.education == []
    assert applicant.technical_qualifications == []
    assert applicant.experiences == []


RESUME_TABLE = """
Shailesh Chandra
Village – Ulkhar, Block – Sarangarh, District – Sarangarh
Bilaigarh, pin – 496450 (CG)
Mail: shaileshchandra886@gmail.com
Mobile: 6267851339

CAREER OBJECTIVE:
Main focus on combining innovative learning, and active research.

ACADEMIC DETAILS :

Grade
Institution
Year
Score & Remarks
10th
standard
Govt. Higher secondary school ulkhar
2018
86% (School Topper)
12th
standard
Govt. Higher secondary school ulkhar
2020
73% (School Topper)
DCA
C. V. Raman University Bilaspur
2022
79.33%
BA
Govt. Lochan Prasad Pandey College
Sarangarh
2023
73%
MA(Pol.sc.) Guru Ghasidas Vishwavidyalaya
Bilaspur
2025
8 CGPA

ACHIEVEMENTS :
NET – Qualified three times continuously
JRF – Qualified in December attempt 2025

CO-CURRICULAR ACTIVITIES :
International Conference- Presented a paper titled Digital Humanities.
National Conference – Presented a paper titled Precision Agriculture.
A three months research work during my masters for the dissertation project.

SKILLS:
Leadership
"""


def test_resume_line_broken_table() -> None:
    applicant = extract_applicant_locally(RESUME_TABLE)
    assert applicant.applicant_name == "Shailesh Chandra"
    assert applicant.phone_number == "6267851339"
    assert applicant.address is not None
    assert "Ulkhar" in applicant.address
    assert "shaileshchandra886@gmail.com" in (applicant.address or "")
    assert len(applicant.education) == 5
    assert applicant.education[0].class_name in {"10th standard", "10th"}
    assert applicant.education[0].percentage and "86%" in applicant.education[0].percentage
    assert applicant.education[4].class_name and "MA" in applicant.education[4].class_name
    assert any(
        t.qualification_type == "Achievements" for t in applicant.technical_qualifications
    )


RESUME_INLINE = """
Anita Verma
Email: anita.verma@example.com
Phone: 9123456780
Address: Sector 14, Noida, UP

EDUCATION
10th | CBSE | 2015 | 90%
12th | CBSE | 2017 | 88%
B.Tech (CSE) from Delhi Technological University, 2021, 8.5 CGPA

EXPERIENCE
Software Engineer at Infosys (2021-2023)
Developer - TCS (2023-2024)

SKILLS
Python, SQL, Communication

PROJECTS
Inventory Manager — built a stock tracking app
"""


def test_resume_inline_and_experience() -> None:
    applicant = extract_applicant_locally(RESUME_INLINE)
    assert applicant.applicant_name == "Anita Verma"
    assert applicant.phone_number == "9123456780"
    assert len(applicant.education) >= 2
    assert any("B" in (e.class_name or "") for e in applicant.education)
    assert len(applicant.experiences) >= 1
    assert any(
        t.qualification_type == "Skills" for t in applicant.technical_qualifications
    )
    assert any(
        t.qualification_type == "Projects" for t in applicant.technical_qualifications
    )


RESUME_BULLET_EDU = """
Rahul Mehta
Mobile: 9988776655
Mail: rahul@mail.com

Educational Qualifications
• BA from State University (2020) - 72%
• MA from Central University (2022) - 7.8 CGPA

Work Experience
State College — Lecturer (2022-2025)

Certifications
UGC NET Qualified
"""


def test_resume_bullet_education_and_certs() -> None:
    applicant = extract_applicant_locally(RESUME_BULLET_EDU)
    assert applicant.applicant_name == "Rahul Mehta"
    assert applicant.phone_number == "9988776655"
    assert len(applicant.education) >= 1
    assert len(applicant.experiences) >= 1
    assert applicant.experiences[0].organization == "State College"
    assert any(
        t.qualification_type == "Certifications"
        for t in applicant.technical_qualifications
    )
