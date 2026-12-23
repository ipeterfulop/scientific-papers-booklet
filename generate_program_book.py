from sqlalchemy import create_engine, MetaData, Table, select, desc, ForeignKey, Column, Integer, String, Text, DateTime, TIMESTAMP, func
from sqlalchemy.orm import relationship, declarative_base, Session
from collections import defaultdict
import json
from document_writer import DocumentWriter
from docx.shared import Inches, Pt
from docx.enum.text import WD_TAB_ALIGNMENT
from db_config import get_database_credentials

# Create base class for declarative models
Base = declarative_base()

# Dictionary to store author index information
author_index = {}  # Will store {(firstname, lastname): {'composed_codes': list}}

# Define the models
class ParticipantType(Base):
    __tablename__ = 'participant_types'
    
    id = Column(Integer, primary_key=True)
    code = Column(String(50))
    # Add other participant type columns as needed
    
    # Relationship to publications
    publications = relationship("Publication", back_populates="participant_type")

class Topic(Base):
    __tablename__ = 'topics'
    
    id = Column(Integer, primary_key=True)
    name = Column(String(255))
    code = Column(String(50))
    category = Column(String(255))  # Added category field
    # Add other topic columns as needed
    
    # Relationship to publications
    publications = relationship("Publication", back_populates="primary_topic", foreign_keys="Publication.primary_topic_id")
    secondary_publications = relationship("Publication", back_populates="secondary_topic", foreign_keys="Publication.secondary_topic_id")

class Publication(Base):
    __tablename__ = 'scientificpapers'
    
    id = Column(Integer, primary_key=True)
    title = Column(Text)
    code = Column(String(50))
    primary_topic_id = Column(Integer, ForeignKey('topics.id'))
    secondary_topic_id = Column(Integer, ForeignKey('topics.id'))
    participant_type_id = Column(Integer, ForeignKey('participant_types.id'))
    submitted_at = Column(DateTime)
    participant_id = Column(Integer, ForeignKey('participants.id'))
    
    # Relationships
    primary_topic = relationship("Topic", back_populates="publications", foreign_keys=[primary_topic_id])
    secondary_topic = relationship("Topic", back_populates="secondary_publications", foreign_keys=[secondary_topic_id])
    participant_type = relationship("ParticipantType", back_populates="publications")
    authors = relationship("Author", back_populates="publication", order_by="Author.position")

class Author(Base):
    __tablename__ = 'authors'
    id = Column(Integer, primary_key=True)
    scientificpaper_id = Column(Integer, ForeignKey('scientificpapers.id'))
    participant_id = Column(Integer, ForeignKey('participants.id'))
    firstname = Column(String(255))
    lastname = Column(String(255))
    position = Column(Integer)
    is_presenting_author = Column(Integer)  # 1 or 0
    publication = relationship("Publication", back_populates="authors")

class Affiliation(Base):
    __tablename__ = 'affiliations'
    id = Column(Integer, primary_key=True)
    institution = Column(String(255))
    department = Column(String(255))
    laboratory = Column(String(255))
    place = Column(String(255))
    country_id = Column(Integer, ForeignKey('countries.id'))
    # Read by AffiliationsProvider as aff.country.name
    country = relationship("Country")

class Country(Base):
    __tablename__ = 'countries'
    id = Column(Integer, primary_key=True)
    name = Column(String(255))

class Participant(Base):
    __tablename__ = 'participants'
    id = Column(Integer, primary_key=True)
    # Add other fields as needed

class AuthorAffiliation(Base):
    __tablename__ = 'author_affiliations'
    id = Column(Integer, primary_key=True)
    author_id = Column(Integer, ForeignKey('authors.id'))
    affiliation_id = Column(Integer, ForeignKey('affiliations.id'))
    position = Column(Integer)

class AffiliationsProvider:
    def __init__(self, scientificpaper_id, session):
        self.scientificpaper_id = scientificpaper_id
        self.session = session

    def get_affiliations(self):
        return (
            self.session.query(Affiliation)
            .join(AuthorAffiliation, Affiliation.id == AuthorAffiliation.affiliation_id)
            .join(Author, Author.id == AuthorAffiliation.author_id)
            .filter(Author.scientificpaper_id == self.scientificpaper_id)
            .order_by(AuthorAffiliation.position)
            .all()
        )

    def get_html_affiliations(self):
        affiliations = self.get_affiliations()
        seen = set()
        aff_strs = []
        for aff in affiliations:
            parts = [
                aff.institution,
                aff.department,
                aff.laboratory,
                aff.place,
                getattr(aff, 'country', None).name if getattr(aff, 'country', None) else None
            ]
            aff_str = ', '.join([p for p in parts if p])
            if aff_str and aff_str not in seen:
                aff_strs.append(aff_str)
                seen.add(aff_str)
        return '; '.join(aff_strs)

# Connection configuration
username, password, host, port, database = get_database_credentials()

# Create SQLAlchemy engine
engine = create_engine(f"mysql+pymysql://{username}:{password}@{host}:{port}/{database}")

# Create session
session = Session(engine)

# Query all necessary data
stmt = (
    select(
        Publication.id,
        Publication.title,
        Publication.participant_id,
        ParticipantType.id.label('participant_type_id'),
        ParticipantType.code.label('participant_type_code'),
        Topic.code.label('topic_code'),
        Topic.name.label('topic_name'),
        Topic.category.label('topic_category'),
        func.concat(
            Topic.code,
            '.',
            func.lpad(Publication.code, 2, '0')
        ).label('composed_code'),
        Author.id.label('author_id'),
        Author.firstname,
        Author.lastname,
        Author.position,
        Author.is_presenting_author
    )
    .join(Topic, Publication.primary_topic_id == Topic.id)
    .join(ParticipantType, Publication.participant_type_id == ParticipantType.id)
    .join(Author, Author.scientificpaper_id == Publication.id)
    .where(Publication.submitted_at.isnot(None))
    .order_by(
        ParticipantType.id,
        func.concat(
            Topic.code,
            '.',
            func.lpad(Publication.code, 2, '0')
        ),
        Author.position
    )
)

results = session.execute(stmt)

# Build the nested dictionary
publications_dict = defaultdict(lambda: defaultdict(list))
paper_map = {}

for row in results:
    topic_key = f"{row.topic_code}: {row.topic_name}"
    pub_key = (row.id, topic_key)
    
    # Add to author index
    author_key = (row.firstname, row.lastname)
    if author_key not in author_index:
        author_index[author_key] = {
            'composed_codes': []
        }
    if row.composed_code not in author_index[author_key]['composed_codes']:
        author_index[author_key]['composed_codes'].append(row.composed_code)
    
    if pub_key not in paper_map:
        pub_data = {
            'scientificpaper_id': row.id,
            'title': row.title,
            'participant_id': row.participant_id,
            'composed_code': row.composed_code,
            'authors': []
        }
        publications_dict[row.participant_type_id][topic_key].append(pub_data)
        paper_map[pub_key] = pub_data
    else:
        pub_data = paper_map[pub_key]
    pub_data['authors'].append({
        'firstname': row.firstname,
        'lastname': row.lastname,
        'position': row.position,
        'is_presenting_author': row.is_presenting_author
    })

publications_dict = {k: dict(v) for k, v in publications_dict.items()}

# Write to DOCX
writer = DocumentWriter()
for participant_type_id, topics in publications_dict.items():
    for topic_key, publications in topics.items():
        writer.add_heading(topic_key, level=2)
        sorted_publications = sorted(publications, key=lambda x: x['composed_code'])
        for pub in sorted_publications:
            # Add the paragraph with code and title (bold)
            p = writer.document.add_paragraph()
            p_format = p.paragraph_format
            indent = Inches(0.75)
            p_format.left_indent = indent
            p_format.first_line_indent = -indent
            p_format.tab_stops.add_tab_stop(indent)

            code_run = p.add_run(f"{pub['composed_code']}\t")
            code_run.bold = True
            writer.set_arial_font(code_run)
            code_run.font.size = Pt(10)

            title_run = p.add_run(pub['title'])
            title_run.bold = True
            writer.set_arial_font(title_run)
            title_run.font.size = Pt(10)

            # Add a line break
            p.add_run().add_break()

            # Add the authors (regular, with presenting author underlined)
            authors_sorted = sorted(pub['authors'], key=lambda a: a['position'])
            for idx, a in enumerate(authors_sorted):
                name = f"{a['firstname']} {a['lastname']}"
                run = p.add_run(name)
                run.bold = False
                run.font.size = Pt(10)
                if a['is_presenting_author']:
                    run.underline = True
                writer.set_arial_font(run)
                if idx < len(authors_sorted) - 1:
                    sep_run = p.add_run("; ")
                    sep_run.font.size = Pt(10)
                    writer.set_arial_font(sep_run)

            # Add affiliations in the same paragraph after a line break
            provider = AffiliationsProvider(pub['scientificpaper_id'], session)
            affiliations = provider.get_html_affiliations()
            if affiliations:
                p.add_run().add_break()
                aff_run = p.add_run(affiliations)
                aff_run.italic = True
                aff_run.font.size = Pt(10)
                writer.set_arial_font(aff_run)

            writer.document.add_paragraph()

# After processing all publications, add the author index to the document
writer.add_heading("Author Index", level=2)

# Sort authors by lastname, then firstname
sorted_authors = sorted(
    author_index.items(),
    key=lambda x: (x[0][1].lower(), x[0][0].lower())  # Sort by lastname, then firstname
)

for (firstname, lastname), data in sorted_authors:
    # Sort composed codes alphabetically
    data['composed_codes'].sort()
    
    # Create paragraph for each author
    p = writer.document.add_paragraph()
    p_format = p.paragraph_format
    indent = Inches(0.75)
    p_format.left_indent = indent
    p_format.first_line_indent = -indent
    
    # Add author name
    name_run = p.add_run(f"{lastname}, {firstname}")
    name_run.bold = True
    writer.set_arial_font(name_run)
    name_run.font.size = Pt(10)
    
    # Add composed codes
    codes_run = p.add_run(f": {', '.join(data['composed_codes'])}")
    writer.set_arial_font(codes_run)
    codes_run.font.size = Pt(10)

output_file = writer.save()
print(f"\nDocument saved as: {output_file}")
session.close()
