from sqlalchemy import create_engine, MetaData, Table, select, desc, ForeignKey, Column, Integer, String, Text, DateTime, TIMESTAMP, func
from sqlalchemy.orm import relationship, declarative_base, Session
from collections import defaultdict
import json
import re
from document_writer import AbstractBookWriter
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from db_config import get_database_credentials


def clean_html_content(content):
    """Remove MS Office conditional HTML from content."""
    if not content:
        return content
    # Remove MS Office conditional comments: [if gte mso...].....</style><![endif]
    pattern = r'\[if gte mso.*?</style>\s*<!\[endif\]'
    cleaned = re.sub(pattern, '', content, flags=re.DOTALL | re.IGNORECASE)
    return cleaned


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
    content = Column(Text)
    thank_and_support_text = Column(Text)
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

    def _build_affiliation_data(self):
        """
        Builds affiliation numbering based on author positions.
        First author's affiliations get numbered first (1, 2, 3...),
        then second author's new affiliations continue (4, 5...), etc.

        Returns tuple: (aff_list, aff_to_number, author_numbers)
        - aff_list: ordered list of unique affiliation strings
        - aff_to_number: dict mapping affiliation string to its number
        - author_numbers: dict mapping author_id to list of affiliation numbers
        """
        # Get all author affiliations ordered by author position, then affiliation position
        author_affs = (
            self.session.query(Author.id, Author.position, Affiliation, AuthorAffiliation.position)
            .join(AuthorAffiliation, Author.id == AuthorAffiliation.author_id)
            .join(Affiliation, Affiliation.id == AuthorAffiliation.affiliation_id)
            .filter(Author.scientificpaper_id == self.scientificpaper_id)
            .order_by(Author.position, AuthorAffiliation.position)
            .all()
        )

        aff_list = []
        aff_to_number = {}
        author_numbers = {}

        for author_id, author_pos, aff, aff_pos in author_affs:
            parts = [
                aff.institution,
                aff.department,
                aff.laboratory,
                aff.place,
                getattr(aff, 'country', None).name if getattr(aff, 'country', None) else None
            ]
            aff_str = ', '.join([p for p in parts if p])
            if not aff_str:
                continue

            # Assign number if this affiliation hasn't been seen yet
            if aff_str not in aff_to_number:
                aff_list.append(aff_str)
                aff_to_number[aff_str] = len(aff_list)  # 1-indexed

            # Add this affiliation number to the author's list
            if author_id not in author_numbers:
                author_numbers[author_id] = []
            num = aff_to_number[aff_str]
            if num not in author_numbers[author_id]:
                author_numbers[author_id].append(num)

        return aff_list, aff_to_number, author_numbers

    def get_numbered_affiliations(self):
        """Returns a list of unique affiliations ordered by author position."""
        aff_list, _, _ = self._build_affiliation_data()
        return aff_list

    def get_author_affiliation_numbers(self):
        """
        Returns a dict mapping author_id to list of affiliation numbers (1-indexed).
        The numbers correspond to the order in get_numbered_affiliations().
        """
        _, _, author_numbers = self._build_affiliation_data()
        return author_numbers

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
        Publication.content,
        Publication.thank_and_support_text,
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
            'content': row.content,
            'thank_and_support_text': row.thank_and_support_text,
            'participant_id': row.participant_id,
            'composed_code': row.composed_code,
            'authors': []
        }
        publications_dict[row.participant_type_id][topic_key].append(pub_data)
        paper_map[pub_key] = pub_data
    else:
        pub_data = paper_map[pub_key]
    pub_data['authors'].append({
        'author_id': row.author_id,
        'firstname': row.firstname,
        'lastname': row.lastname,
        'position': row.position,
        'is_presenting_author': row.is_presenting_author
    })

publications_dict = {k: dict(v) for k, v in publications_dict.items()}

# Write to DOCX
writer = AbstractBookWriter()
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

            # Get affiliation numbers for each author
            provider = AffiliationsProvider(pub['scientificpaper_id'], session)
            author_aff_numbers = provider.get_author_affiliation_numbers()

            # Add the authors (regular, with presenting author underlined, with superscript affiliation numbers)
            authors_sorted = sorted(pub['authors'], key=lambda a: a['position'])
            for idx, a in enumerate(authors_sorted):
                name = f"{a['firstname']} {a['lastname']}"
                run = p.add_run(name)
                run.bold = False
                run.font.size = Pt(10)
                if a['is_presenting_author']:
                    run.underline = True
                writer.set_arial_font(run)

                # Add superscript affiliation numbers for this author
                aff_nums = author_aff_numbers.get(a['author_id'], [])
                if aff_nums:
                    aff_nums_str = ','.join(str(n) for n in aff_nums)
                    aff_run = p.add_run(aff_nums_str)
                    aff_run.font.superscript = True
                    aff_run.font.size = Pt(10)
                    writer.set_arial_font(aff_run)

                if idx < len(authors_sorted) - 1:
                    sep_run = p.add_run("; ")
                    sep_run.font.size = Pt(10)
                    writer.set_arial_font(sep_run)

            # Add affiliations in the same paragraph, each on a new line with superscript numbers
            affiliations_list = provider.get_numbered_affiliations()
            if affiliations_list:
                for idx, aff_str in enumerate(affiliations_list):
                    # Add line break before each affiliation
                    p.add_run().add_break()

                    # Add superscript number
                    num_run = p.add_run(str(idx + 1))
                    num_run.font.superscript = True
                    num_run.italic = True
                    num_run.font.size = Pt(10)
                    writer.set_arial_font(num_run)

                    # Add affiliation text
                    aff_run = p.add_run(aff_str)
                    aff_run.italic = True
                    aff_run.font.size = Pt(10)
                    writer.set_arial_font(aff_run)

            # Add the abstract content (HTML) after affiliations in a new justified paragraph
            if pub.get('content'):
                writer.document.add_paragraph()  # Empty paragraph between affiliations and content
                content_p = writer.document.add_paragraph()
                content_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                content_p.paragraph_format.left_indent = Cm(2)
                cleaned_content = clean_html_content(pub['content'])
                writer.add_html_content_to_paragraph(content_p, cleaned_content)

            writer.add_acknowledgements(pub['thank_and_support_text'])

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
