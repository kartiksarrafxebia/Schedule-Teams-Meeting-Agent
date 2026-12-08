from pathlib import Path

from sqlalchemy import String, create_engine, select
from sqlalchemy.orm import DeclarativeBase, Mapped, Session, sessionmaker, mapped_column

STATUS_SCHEDULED = "SCHEDULED"
STATUS_CANCELLED = "CANCELLED"
MEETING_STATUS = (STATUS_SCHEDULED, STATUS_CANCELLED)

# Absolute path: the same database file whichever folder the app is started from.
DB_PATH = Path(__file__).resolve().parent / "my_database.db"

engine = create_engine(
    f"sqlite:///{DB_PATH}", connect_args={"check_same_thread": False}
)

SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

# 1. Define the base class and your Model
class Base(DeclarativeBase):
  pass

def get_db():
  db = SessionLocal()
  try:
    yield db
  finally:
    db.close()

class Meeting(Base):
  __tablename__ = "Meeting"

  meetingId: Mapped[int] = mapped_column(primary_key=True)
  meetingName: Mapped[str] = mapped_column(String(500))
  requiredUsers: Mapped[str] = mapped_column(String(500))
  optionalUsers: Mapped[str | None] = mapped_column(String(500), nullable=True)
  meetingSubject: Mapped[str] = mapped_column(String(500))
  meetingBody: Mapped[str] = mapped_column(String(1000))
  meetingStartTime: Mapped[str] = mapped_column(String(50))
  meetingDurationInMinutes: Mapped[str] = mapped_column(String(50))
  meetingLocation: Mapped[str] = mapped_column(String(50))
  meetingStatus: Mapped[str] = mapped_column(String(50))

  # No custom __init__: SQLAlchemy's default constructor accepts the column names as keywords.

  # Helper method to create and save a new meeting
  @classmethod
  def createMeeting(cls, session: Session, meetingName: str, requiredUsers: str,
                    meetingSubject: str, meetingBody: str, meetingStartTime: str, meetingDurationInMinutes: str,
                    meetingLocation: str, optionalUsers: str | None = None) -> "Meeting":
    new_meeting = cls(meetingName=meetingName, requiredUsers=requiredUsers, optionalUsers=optionalUsers,
                      meetingSubject=meetingSubject, meetingBody=meetingBody, meetingStartTime=meetingStartTime,
                      meetingDurationInMinutes=meetingDurationInMinutes, meetingLocation=meetingLocation,
                      meetingStatus=STATUS_SCHEDULED)
    session.add(new_meeting)
    session.commit()
    return new_meeting

  # Helper method to update a meeting
  @classmethod
  def updateMeeting(cls, session: Session, meetingId: int, meetingName: str, requiredUsers: str,
                    meetingSubject: str, meetingBody: str, meetingStartTime: str, meetingDurationInMinutes: str,
                    meetingLocation: str, optionalUsers: str | None = None) -> "Meeting | None":
    stmt = select(cls).where(cls.meetingId == meetingId)
    meeting = session.scalars(stmt).first()
    if meeting:
      meeting.meetingName = meetingName
      meeting.requiredUsers = requiredUsers
      meeting.optionalUsers = optionalUsers
      meeting.meetingSubject = meetingSubject
      meeting.meetingBody = meetingBody
      meeting.meetingStartTime = meetingStartTime
      meeting.meetingDurationInMinutes = meetingDurationInMinutes
      meeting.meetingLocation = meetingLocation
      meeting.meetingStatus = STATUS_SCHEDULED
      session.commit()
      return meeting
    return None

  # Helper method to cancel a meeting
  @classmethod
  def cancelMeeting(cls, session: Session, meetingId: int) -> bool:
    stmt = select(cls).where(cls.meetingId == meetingId)
    meeting = session.scalars(stmt).first()
    if meeting:
        meeting.meetingStatus = STATUS_CANCELLED
        session.commit()
        return True
    return False

# Helper method to get all meeting
  @classmethod
  def getAllMeetings(cls, session: Session) -> "list[Meeting]":
    stmt = select(cls)
    meetings = session.scalars(stmt).all()
    return meetings

# Create the Meeting table on first run (does nothing if it already exists).
Base.metadata.create_all(engine)
