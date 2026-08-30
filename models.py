from datetime import datetime
from sqlalchemy import Column, Integer, String, DateTime
from database import Base

class Asset(Base):
    __tablename__ = "assets"

    id = Column(Integer, primary_key=True, index=True)
    asset_code = Column(String, unique=True, index=True)
    description = Column(String, nullable=True)
    location = Column(String, nullable=True)
    photo_path = Column(String, nullable=True)
    qr_data = Column(String, nullable=True)
    scanned_at = Column(DateTime, default=datetime.now)
