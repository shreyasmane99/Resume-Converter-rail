from pydantic import BaseModel, Field
from typing import List, Optional


class Experience(BaseModel):
    employer: str = ""
    client: str = "N/A"
    title: str = ""
    start_date: str = ""
    end_date: str = ""
    bullets: List[str] = Field(default_factory=list)
    technologies: str = "N/A"


class Education(BaseModel):
    institution: str = ""
    start_date: Optional[str] = ""
    end_date: str = ""
    major: str = ""


class ExtraSection(BaseModel):
    """A resume section that does NOT exist in the Elliot template."""
    title: str = ""
    content: List[str] = Field(default_factory=list)


class ResumeData(BaseModel):
    candidate_name: str = ""
    title_role: str = ""
    city_country: str = ""
    summary: str = ""
    experience: List[Experience] = Field(default_factory=list)
    education: List[Education] = Field(default_factory=list)
    skills_and_certifications: List[str] = Field(default_factory=list)
    extra_sections: List[ExtraSection] = Field(default_factory=list)
