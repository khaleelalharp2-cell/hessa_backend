from fastapi import FastAPI, APIRouter, HTTPException, Depends, WebSocket, WebSocketDisconnect
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from fastapi.responses import FileResponse
from dotenv import load_dotenv
from starlette.middleware.cors import CORSMiddleware
from motor.motor_asyncio import AsyncIOMotorClient
import os
import logging
from pathlib import Path
from pydantic import BaseModel, EmailStr, Field
from typing import List, Optional, Dict, Any
import uuid
from datetime import datetime, timedelta, timezone
import bcrypt
import jwt
import json
import httpx
import base64
import io
from PyPDF2 import PdfReader
from docx import Document as DocxDocument
from openai import AsyncOpenAI

# Initialize OpenAI client
def get_openai_client():
    api_key = os.environ.get('OPENAI_API_KEY') or os.environ.get('EMERGENT_LLM_KEY')
    if api_key:
        return AsyncOpenAI(api_key=api_key)
    return None

ROOT_DIR = Path(__file__).parent
load_dotenv(ROOT_DIR / '.env')

# MongoDB connection
mongo_url = os.environ.get('MONGO_URL', '')
if not mongo_url:
    raise ValueError("MONGO_URL environment variable is required")
client = AsyncIOMotorClient(mongo_url)
db = client[os.environ.get('DB_NAME', 'digital_teach_hub')]

# JWT Config
SECRET_KEY = os.environ.get('JWT_SECRET', 'digital-teach-hub-secret-key-2025')
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_DAYS = 30

# Security
security = HTTPBearer()

# Create the main app without a prefix
app = FastAPI()

# Create a router with the /api prefix
api_router = APIRouter(prefix="/api")

# Health check endpoint for Render
@api_router.get("/health")
async def health_check():
    """Health check endpoint for monitoring"""
    try:
        # Check database connection
        await db.command('ping')
        return {
            "status": "healthy",
            "database": "connected",
            "timestamp": datetime.utcnow().isoformat()
        }
    except Exception as e:
        return {
            "status": "unhealthy",
            "database": "disconnected",
            "error": str(e),
            "timestamp": datetime.utcnow().isoformat()
        }

# ============= MODELS =============

class UserRole(str):
    TEACHER = "teacher"
    STUDENT = "student"

class User(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    email: EmailStr
    name: str
    role: str  # teacher or student
    created_at: datetime = Field(default_factory=datetime.utcnow)

class UserRegister(BaseModel):
    email: EmailStr
    name: str
    role: str

class UserLogin(BaseModel):
    email: EmailStr

class Class(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    name: str
    description: str
    subject: str
    teacher_id: str
    class_code: str = Field(default_factory=lambda: str(uuid.uuid4())[:8].upper())
    student_ids: List[str] = []
    created_at: datetime = Field(default_factory=datetime.utcnow)

class ClassCreate(BaseModel):
    name: str
    description: str
    subject: str

class ClassJoin(BaseModel):
    class_code: str

class ContentItem(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    class_id: str
    title: str
    description: str
    content_type: str  # pdf, image, video, link
    content_data: str  # base64 or URL
    created_by: str
    created_at: datetime = Field(default_factory=datetime.utcnow)

class ContentCreate(BaseModel):
    class_id: str
    title: str
    description: str
    content_type: str
    content_data: str

class Assignment(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    class_id: str
    title: str
    description: str
    due_date: Optional[datetime] = None
    max_score: int = 100
    created_by: str
    created_at: datetime = Field(default_factory=datetime.utcnow)

class AssignmentCreate(BaseModel):
    class_id: str
    title: str
    description: str
    due_date: Optional[str] = None
    max_score: int = 100

class Submission(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    assignment_id: str
    student_id: str
    content: str
    files: List[str] = []  # base64 files
    submitted_at: datetime = Field(default_factory=datetime.utcnow)
    score: Optional[int] = None
    feedback: Optional[str] = None
    ai_analysis: Optional[str] = None

class SubmissionCreate(BaseModel):
    assignment_id: str
    content: str
    files: List[str] = []

class Test(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    class_id: str
    title: str
    description: str
    questions: List[Dict[str, Any]] = []
    duration_minutes: int = 60
    created_by: str
    created_at: datetime = Field(default_factory=datetime.utcnow)

class TestCreate(BaseModel):
    class_id: str
    title: str
    description: str
    questions: List[Dict[str, Any]]
    duration_minutes: int = 60

class TestSubmission(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    test_id: str
    student_id: str
    answers: List[Dict[str, Any]] = []
    score: Optional[int] = None
    submitted_at: datetime = Field(default_factory=datetime.utcnow)

class TestSubmissionCreate(BaseModel):
    test_id: str
    answers: List[Dict[str, Any]]

class Message(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    class_id: str
    sender_id: str
    sender_name: str
    content: str
    created_at: datetime = Field(default_factory=datetime.utcnow)

class MessageCreate(BaseModel):
    class_id: str
    content: str

class ChatMessage(BaseModel):
    id: str = Field(default_factory=lambda: str(uuid.uuid4()))
    class_id: str
    sender_id: str
    sender_name: str
    sender_role: str  # 'teacher' or 'student'
    content: str
    created_at: datetime = Field(default_factory=datetime.utcnow)

class ChatMessageCreate(BaseModel):
    class_id: str
    content: str

class AIChatRequest(BaseModel):
    message: str
    session_id: str
    class_id: str

# ============= HELPER FUNCTIONS =============

def clean_mongo_doc(doc):
    """Remove MongoDB _id field from document"""
    if isinstance(doc, dict) and "_id" in doc:
        del doc["_id"]
    return doc

# ============= PUSH NOTIFICATIONS =============

async def send_push_notification(push_tokens: List[str], title: str, body: str, data: dict = None):
    """Send push notification to multiple users via Expo Push Service"""
    if not push_tokens:
        return
    
    # Filter valid Expo push tokens
    valid_tokens = [t for t in push_tokens if t and t.startswith('ExponentPushToken[')]
    if not valid_tokens:
        return
    
    messages = []
    for token in valid_tokens:
        message = {
            "to": token,
            "sound": "default",
            "title": title,
            "body": body,
            "data": data or {}
        }
        messages.append(message)
    
    try:
        async with httpx.AsyncClient() as client:
            response = await client.post(
                "https://exp.host/--/api/v2/push/send",
                json=messages,
                headers={
                    "Accept": "application/json",
                    "Content-Type": "application/json"
                }
            )
            logger.info(f"Push notification sent: {response.status_code}")
    except Exception as e:
        logger.error(f"Failed to send push notification: {e}")

async def notify_class_students(class_id: str, title: str, body: str, data: dict = None, exclude_user: str = None):
    """Send notification to all students in a class"""
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        return
    
    student_ids = class_data.get("student_ids", [])
    if exclude_user and exclude_user in student_ids:
        student_ids = [s for s in student_ids if s != exclude_user]
    
    if not student_ids:
        return
    
    # Get push tokens for all students
    students = await db.users.find(
        {"id": {"$in": student_ids}, "push_token": {"$exists": True, "$ne": None}}
    ).to_list(100)
    
    push_tokens = [s.get("push_token") for s in students if s.get("push_token")]
    await send_push_notification(push_tokens, title, body, data)

async def notify_single_user(user_id: str, title: str, body: str, data: dict = None):
    """Send notification to a single user"""
    user = await db.users.find_one({"id": user_id, "push_token": {"$exists": True, "$ne": None}})
    if user and user.get("push_token"):
        await send_push_notification([user["push_token"]], title, body, data)

def clean_mongo_list(docs):
    """Remove MongoDB _id field from list of documents"""
    for doc in docs:
        clean_mongo_doc(doc)
    return docs

def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode('utf-8'), bcrypt.gensalt()).decode('utf-8')

def verify_password(password: str, hashed: str) -> bool:
    return bcrypt.checkpw(password.encode('utf-8'), hashed.encode('utf-8'))

def create_access_token(data: dict) -> str:
    to_encode = data.copy()
    expire = datetime.utcnow() + timedelta(days=ACCESS_TOKEN_EXPIRE_DAYS)
    to_encode.update({"exp": expire})
    return jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)

async def get_current_user(credentials: HTTPAuthorizationCredentials = Depends(security)) -> dict:
    try:
        token = credentials.credentials
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        user_id = payload.get("user_id")
        if user_id is None:
            raise HTTPException(status_code=401, detail="Invalid token")
        
        user = await db.users.find_one({"id": user_id})
        if user is None:
            raise HTTPException(status_code=401, detail="User not found")
        
        return user
    except jwt.ExpiredSignatureError:
        raise HTTPException(status_code=401, detail="Token expired")
    except Exception:
        raise HTTPException(status_code=401, detail="Invalid token")

# ============= AUTH ROUTES =============

@api_router.post("/auth/register")
async def register(user_data: UserRegister):
    # Check if user exists
    existing = await db.users.find_one({"email": user_data.email})
    if existing:
        raise HTTPException(status_code=400, detail="Email already registered")
    
    # Create user
    user = User(
        email=user_data.email,
        name=user_data.name,
        role=user_data.role
    )
    
    await db.users.insert_one(user.dict())
    
    # Create token
    token = create_access_token({"user_id": user.id, "role": user.role})
    
    return {
        "token": token,
        "user": {
            "id": user.id,
            "email": user.email,
            "name": user.name,
            "role": user.role
        }
    }

@api_router.post("/auth/login")
async def login(credentials: UserLogin):
    user = await db.users.find_one({"email": credentials.email})
    if not user:
        raise HTTPException(status_code=401, detail="Invalid credentials")
    
    token = create_access_token({"user_id": user["id"], "role": user["role"]})
    
    return {
        "token": token,
        "user": {
            "id": user["id"],
            "email": user["email"],
            "name": user["name"],
            "role": user["role"]
        }
    }

@api_router.post("/auth/check-user")
async def check_user(data: dict):
    """Check if user exists and return their role"""
    email = data.get("email", "").lower().strip()
    if not email:
        raise HTTPException(status_code=400, detail="Email is required")
    
    user = await db.users.find_one({"email": email})
    if not user:
        raise HTTPException(status_code=404, detail="User not found")
    
    return {
        "exists": True,
        "role": user["role"]
    }

@api_router.get("/auth/me")
async def get_me(current_user: dict = Depends(get_current_user)):
    return {
        "id": current_user["id"],
        "email": current_user["email"],
        "name": current_user["name"],
        "role": current_user["role"]
    }

# ============= CLASS ROUTES =============

@api_router.post("/users/push-token")
async def save_push_token(token_data: dict, current_user: dict = Depends(get_current_user)):
    """Save user's push notification token"""
    push_token = token_data.get("push_token")
    if not push_token:
        raise HTTPException(status_code=400, detail="Push token is required")
    
    await db.users.update_one(
        {"id": current_user["id"]},
        {"$set": {"push_token": push_token}}
    )
    
    return {"message": "Push token saved successfully"}

@api_router.post("/classes", response_model=Class)
async def create_class(class_data: ClassCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can create classes")
    
    new_class = Class(
        name=class_data.name,
        description=class_data.description,
        subject=class_data.subject,
        teacher_id=current_user["id"]
    )
    
    await db.classes.insert_one(new_class.dict())
    return new_class

@api_router.get("/classes")
async def get_classes(current_user: dict = Depends(get_current_user)):
    if current_user["role"] == "teacher":
        classes = await db.classes.find({"teacher_id": current_user["id"]}).to_list(100)
    else:
        classes = await db.classes.find({"student_ids": current_user["id"]}).to_list(100)
    
    return clean_mongo_list(classes)

@api_router.get("/classes/{class_id}")
async def get_class(class_id: str, current_user: dict = Depends(get_current_user)):
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    # Check access
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    return clean_mongo_doc(class_data)

@api_router.post("/classes/join")
async def join_class(join_data: ClassJoin, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "student":
        raise HTTPException(status_code=403, detail="Only students can join classes")
    
    class_data = await db.classes.find_one({"class_code": join_data.class_code})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    # Check if already joined
    if current_user["id"] in class_data["student_ids"]:
        raise HTTPException(status_code=400, detail="Already joined this class")
    
    # Add student to class
    await db.classes.update_one(
        {"id": class_data["id"]},
        {"$push": {"student_ids": current_user["id"]}}
    )
    
    # Remove MongoDB's _id field
    if "_id" in class_data:
        del class_data["_id"]
    
    return {"message": "Successfully joined class", "class": class_data}

@api_router.get("/classes/{class_id}/students")
async def get_class_students(class_id: str, current_user: dict = Depends(get_current_user)):
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Get student details
    students = []
    for student_id in class_data["student_ids"]:
        student = await db.users.find_one({"id": student_id})
        if student:
            students.append({
                "id": student["id"],
                "name": student["name"],
                "email": student["email"]
            })
    
    return students

@api_router.delete("/classes/{class_id}")
async def delete_class(class_id: str, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can delete classes")
    
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Delete class and all related data
    await db.classes.delete_one({"id": class_id})
    await db.content.delete_many({"class_id": class_id})
    await db.assignments.delete_many({"class_id": class_id})
    await db.tests.delete_many({"class_id": class_id})
    await db.messages.delete_many({"class_id": class_id})
    
    return {"message": "Class deleted successfully"}

# ============= CONTENT ROUTES =============

@api_router.post("/content")
async def create_content(content_data: ContentCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can create content")
    
    # Verify class ownership
    class_data = await db.classes.find_one({"id": content_data.class_id})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    content = ContentItem(
        class_id=content_data.class_id,
        title=content_data.title,
        description=content_data.description,
        content_type=content_data.content_type,
        content_data=content_data.content_data,
        created_by=current_user["id"]
    )
    
    await db.content.insert_one(content.dict())
    
    # Send push notification to students
    await notify_class_students(
        content_data.class_id,
        "محتوى جديد 📚",
        f"تم إضافة محتوى جديد: {content_data.title}",
        {"type": "new_content", "classId": content_data.class_id, "contentId": content.id}
    )
    
    return content

@api_router.get("/content/class/{class_id}")
async def get_class_content(class_id: str, current_user: dict = Depends(get_current_user)):
    # Verify access
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    content_items = await db.content.find({"class_id": class_id}).to_list(100)
    return clean_mongo_list(content_items)

@api_router.delete("/content/{content_id}")
async def delete_content(content_id: str, current_user: dict = Depends(get_current_user)):
    # Only teachers can delete content
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can delete content")
    
    # Find the content
    content = await db.content.find_one({"id": content_id})
    if not content:
        raise HTTPException(status_code=404, detail="Content not found")
    
    # Verify teacher owns the class
    class_data = await db.classes.find_one({"id": content["class_id"]})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Delete the content
    await db.content.delete_one({"id": content_id})
    
    return {"message": "Content deleted successfully"}

# ============= ASSIGNMENT ROUTES =============

@api_router.post("/assignments")
async def create_assignment(assignment_data: AssignmentCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can create assignments")
    
    # Verify class ownership
    class_data = await db.classes.find_one({"id": assignment_data.class_id})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    due_date = None
    if assignment_data.due_date:
        due_date = datetime.fromisoformat(assignment_data.due_date)
    
    assignment = Assignment(
        class_id=assignment_data.class_id,
        title=assignment_data.title,
        description=assignment_data.description,
        due_date=due_date,
        max_score=assignment_data.max_score,
        created_by=current_user["id"]
    )
    
    await db.assignments.insert_one(assignment.dict())
    
    # Send push notification to students
    await notify_class_students(
        assignment_data.class_id,
        "مهمة جديدة 📝",
        f"تم إضافة مهمة جديدة: {assignment_data.title}",
        {"type": "new_assignment", "classId": assignment_data.class_id, "assignmentId": assignment.id}
    )
    
    return assignment

@api_router.get("/assignments/class/{class_id}")
async def get_class_assignments(class_id: str, current_user: dict = Depends(get_current_user)):
    # Verify access
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    assignments = await db.assignments.find({"class_id": class_id}).to_list(100)
    return clean_mongo_list(assignments)

@api_router.delete("/assignments/{assignment_id}")
async def delete_assignment(assignment_id: str, current_user: dict = Depends(get_current_user)):
    """Delete an assignment and all its submissions (teacher only)"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can delete assignments")
    
    # Verify assignment exists
    assignment = await db.assignments.find_one({"id": assignment_id})
    if not assignment:
        raise HTTPException(status_code=404, detail="Assignment not found")
    
    # Verify teacher owns the class
    class_data = await db.classes.find_one({"id": assignment["class_id"]})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Delete all submissions for this assignment
    await db.submissions.delete_many({"assignment_id": assignment_id})
    
    # Delete the assignment
    await db.assignments.delete_one({"id": assignment_id})
    
    logger.info(f"Assignment {assignment_id} deleted by teacher {current_user['id']}")
    return {"message": "Assignment deleted successfully"}

@api_router.post("/submissions")
async def submit_assignment(submission_data: SubmissionCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "student":
        raise HTTPException(status_code=403, detail="Only students can submit assignments")
    
    # Verify assignment exists
    assignment = await db.assignments.find_one({"id": submission_data.assignment_id})
    if not assignment:
        raise HTTPException(status_code=404, detail="Assignment not found")
    
    # Check if deadline has passed
    if assignment.get("due_date"):
        due_date = assignment["due_date"]
        if isinstance(due_date, str):
            due_date = datetime.fromisoformat(due_date.replace('Z', '+00:00'))
        if datetime.now(timezone.utc) > due_date.replace(tzinfo=timezone.utc) if due_date.tzinfo is None else due_date:
            raise HTTPException(status_code=400, detail="انتهى موعد تسليم هذا التكليف")
    
    # Check if already submitted
    existing = await db.submissions.find_one({
        "assignment_id": submission_data.assignment_id,
        "student_id": current_user["id"]
    })
    if existing:
        raise HTTPException(status_code=400, detail="Already submitted")
    
    submission = Submission(
        assignment_id=submission_data.assignment_id,
        student_id=current_user["id"],
        content=submission_data.content,
        files=submission_data.files
    )
    
    await db.submissions.insert_one(submission.dict())
    return submission

@api_router.get("/submissions/assignment/{assignment_id}")
async def get_assignment_submissions(assignment_id: str, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can view submissions")
    
    submissions = await db.submissions.find({"assignment_id": assignment_id}).to_list(100)
    
    # Enrich with student info
    for sub in submissions:
        student = await db.users.find_one({"id": sub["student_id"]})
        if student:
            sub["student_name"] = student["name"]
    
    return clean_mongo_list(submissions)

@api_router.get("/submissions/my/{assignment_id}")
async def get_my_submission(assignment_id: str, current_user: dict = Depends(get_current_user)):
    """Get the current student's submission for an assignment"""
    if current_user["role"] != "student":
        raise HTTPException(status_code=403, detail="Only students can view their submissions")
    
    submission = await db.submissions.find_one({
        "assignment_id": assignment_id,
        "student_id": current_user["id"]
    })
    
    if not submission:
        raise HTTPException(status_code=404, detail="Submission not found")
    
    return clean_mongo_doc(submission)

@api_router.put("/submissions/{submission_id}/grade")
async def grade_submission(submission_id: str, grade_data: dict, current_user: dict = Depends(get_current_user)):
    """Grade a student's submission"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can grade submissions")
    
    submission = await db.submissions.find_one({"id": submission_id})
    if not submission:
        raise HTTPException(status_code=404, detail="Submission not found")
    
    # Verify teacher owns the class
    assignment = await db.assignments.find_one({"id": submission["assignment_id"]})
    if not assignment:
        raise HTTPException(status_code=404, detail="Assignment not found")
    
    class_data = await db.classes.find_one({"id": assignment["class_id"]})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Update submission with grade and feedback
    update_data = {}
    if "score" in grade_data:
        update_data["score"] = grade_data["score"]
    if "feedback" in grade_data:
        update_data["feedback"] = grade_data["feedback"]
    
    if update_data:
        await db.submissions.update_one(
            {"id": submission_id},
            {"$set": update_data}
        )
    
    # Send push notification to student
    if "score" in grade_data:
        await notify_single_user(
            submission["student_id"],
            "تم تقييم مهمتك ✅",
            f"حصلت على {grade_data['score']} في مهمة: {assignment['title']}",
            {"type": "assignment_graded", "classId": assignment["class_id"], "assignmentId": assignment["id"]}
        )
    
    # Get updated submission
    updated = await db.submissions.find_one({"id": submission_id})
    return clean_mongo_doc(updated)

@api_router.post("/submissions/{submission_id}/analyze")
async def analyze_submission(submission_id: str, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can analyze submissions")
    
    submission = await db.submissions.find_one({"id": submission_id})
    if not submission:
        raise HTTPException(status_code=404, detail="Submission not found")
    
    # Get assignment details
    assignment = await db.assignments.find_one({"id": submission["assignment_id"]})
    if not assignment:
        raise HTTPException(status_code=404, detail="Assignment not found")
    
    # Use AI to analyze
    try:
        # Get files from submission
        files = submission.get('files', [])
        logger.info(f"Analyzing submission {submission_id} with {len(files)} files")
        
        # Separate files by type
        image_files = []
        pdf_files = []
        word_files = []
        
        for f in files:
            if f and isinstance(f, str):
                # Check if it's a PDF
                if f.startswith('data:application/pdf') or f.startswith('JVBER') or 'pdf' in f[:50].lower():
                    pdf_files.append(f)
                # Check if it's a Word document (.docx)
                elif f.startswith('data:application/vnd.openxmlformats-officedocument.wordprocessingml') or \
                     f.startswith('UEsDB') or 'wordprocessingml' in f[:100].lower():
                    word_files.append(f)
                # Check if it's an image
                elif f.startswith('data:image') or f.startswith('/9j/') or f.startswith('iVBOR') or f.startswith('R0lGOD'):
                    image_files.append(f)
                # Check raw base64 patterns
                elif len(f) > 100:
                    # PDF starts with %PDF which is JVBERi0 in base64
                    if 'JVBERi0' in f[:20]:
                        pdf_files.append(f)
                    # DOCX starts with PK (ZIP) which is UEsDB in base64
                    elif f.startswith('UEsDB'):
                        word_files.append(f)
                    else:
                        # Assume it's an image
                        image_files.append(f)
        
        logger.info(f"Found {len(image_files)} images, {len(pdf_files)} PDFs, {len(word_files)} Word docs")
        
        # Extract text from PDFs
        pdf_text_content = ""
        if pdf_files:
            logger.info("Extracting text from PDF files...")
            for i, pdf_data in enumerate(pdf_files[:3]):  # Limit to 3 PDFs
                try:
                    # Extract base64 data
                    if ',' in pdf_data:
                        base64_data = pdf_data.split(',')[1]
                    elif pdf_data.startswith('JVBER') or pdf_data.startswith('JVBERi0'):
                        base64_data = pdf_data
                    else:
                        base64_data = pdf_data.replace('data:application/pdf;base64,', '')
                    
                    # Decode PDF
                    pdf_bytes = base64.b64decode(base64_data)
                    pdf_file = io.BytesIO(pdf_bytes)
                    
                    # Read PDF
                    reader = PdfReader(pdf_file)
                    text_pages = []
                    for page_num, page in enumerate(reader.pages[:10]):  # Limit to 10 pages
                        page_text = page.extract_text()
                        if page_text:
                            text_pages.append(f"صفحة {page_num + 1}:\n{page_text}")
                    
                    if text_pages:
                        pdf_text_content += f"\n\n--- محتوى ملف PDF {i + 1} ---\n"
                        pdf_text_content += "\n".join(text_pages)
                        pdf_text_content += f"\n--- نهاية ملف PDF {i + 1} ---\n"
                        logger.info(f"Extracted {len(text_pages)} pages from PDF {i + 1}")
                    else:
                        pdf_text_content += f"\n\n(ملف PDF {i + 1}: لم يتمكن النظام من استخراج النص - قد يحتوي على صور فقط)\n"
                        
                except Exception as pdf_error:
                    logger.error(f"PDF extraction error: {pdf_error}")
                    pdf_text_content += f"\n\n(ملف PDF {i + 1}: حدث خطأ في القراءة)\n"
        
        # Extract text from Word documents
        word_text_content = ""
        if word_files:
            logger.info("Extracting text from Word files...")
            for i, word_data in enumerate(word_files[:3]):  # Limit to 3 Word docs
                try:
                    # Extract base64 data
                    if ',' in word_data:
                        base64_data = word_data.split(',')[1]
                    else:
                        base64_data = word_data
                    
                    # Decode Word document
                    word_bytes = base64.b64decode(base64_data)
                    word_file = io.BytesIO(word_bytes)
                    
                    # Read Word document
                    doc = DocxDocument(word_file)
                    paragraphs = []
                    for para in doc.paragraphs[:100]:  # Limit to 100 paragraphs
                        if para.text.strip():
                            paragraphs.append(para.text)
                    
                    if paragraphs:
                        word_text_content += f"\n\n--- محتوى ملف Word {i + 1} ---\n"
                        word_text_content += "\n".join(paragraphs)
                        word_text_content += f"\n--- نهاية ملف Word {i + 1} ---\n"
                        logger.info(f"Extracted {len(paragraphs)} paragraphs from Word {i + 1}")
                    else:
                        word_text_content += f"\n\n(ملف Word {i + 1}: الملف فارغ أو لا يحتوي على نص)\n"
                        
                except Exception as word_error:
                    logger.error(f"Word extraction error: {word_error}")
                    word_text_content += f"\n\n(ملف Word {i + 1}: حدث خطأ في القراءة)\n"
        
        # Build base prompt
        base_prompt = f"""قم بتحليل وتقييم هذا الواجب:

عنوان الواجب: {assignment['title']}
وصف الواجب: {assignment['description']}
الدرجة القصوى: {assignment['max_score']}

إجابة الطالب (النص المكتوب):
{submission.get('content', 'لا يوجد نص مكتوب')}
"""
        
        # Add PDF content if available
        if pdf_text_content:
            base_prompt += f"\n\n=== محتوى ملفات PDF المرفقة ==={pdf_text_content}\n=== نهاية ملفات PDF ===\n"
        
        # Add Word content if available
        if word_text_content:
            base_prompt += f"\n\n=== محتوى ملفات Word المرفقة ==={word_text_content}\n=== نهاية ملفات Word ===\n"

        image_analysis_result = ""
        
        # If there are images, analyze them with vision model first
        if image_files:
            logger.info("Using vision model to analyze images...")
            try:
                client = get_openai_client()
                if client:
                    # Prepare images for vision model (limit to 3)
                    image_contents = []
                    for img in image_files[:3]:
                        # Extract base64 data
                        if ',' in img:
                            base64_data = img.split(',')[1]
                            media_type = img.split(';')[0].split(':')[1] if ':' in img else 'image/jpeg'
                        else:
                            base64_data = img.replace('data:image/jpeg;base64,', '').replace('data:image/png;base64,', '')
                            media_type = 'image/jpeg'
                        image_contents.append({
                            "type": "image_url",
                            "image_url": {"url": f"data:{media_type};base64,{base64_data}"}
                        })
                    
                    vision_prompt = f"""حلل الصور المرفقة التالية التي قدمها الطالب كجزء من واجبه.

عنوان الواجب: {assignment['title']}
وصف الواجب: {assignment['description']}

صف بالتفصيل:
1. محتوى كل صورة
2. جودة العمل المقدم في الصور
3. مدى ارتباط الصور بالواجب المطلوب
"""
                    messages = [
                        {"role": "system", "content": "أنت مساعد ذكي متخصص في تحليل الصور والواجبات الدراسية. حلل الصور المرفقة بدقة وصف محتواها بالتفصيل باللغة العربية."},
                        {"role": "user", "content": [{"type": "text", "text": vision_prompt}] + image_contents}
                    ]
                    
                    vision_response = await client.chat.completions.create(
                        model="gpt-4o",
                        messages=messages,
                        max_tokens=2000
                    )
                    image_analysis_result = vision_response.choices[0].message.content
                    logger.info(f"Vision analysis completed: {len(str(image_analysis_result))} chars")
                
            except Exception as vision_error:
                logger.error(f"Vision analysis error: {vision_error}")
                image_analysis_result = f"(لم يتمكن النظام من تحليل الصور: {str(vision_error)})"
        
        # Now create the final analysis with text model
        final_prompt = base_prompt
        
        if image_files:
            final_prompt += f"\n\nعدد الصور المرفقة: {len(image_files)} صورة\n"
            if image_analysis_result:
                final_prompt += f"\n--- تحليل الصور المرفقة ---\n{image_analysis_result}\n--- نهاية تحليل الصور ---\n"
        
        # Summary of files
        files_summary = []
        if pdf_files:
            files_summary.append(f"{len(pdf_files)} ملف PDF")
        if word_files:
            files_summary.append(f"{len(word_files)} ملف Word")
        if image_files:
            files_summary.append(f"{len(image_files)} صورة")
        
        if files_summary:
            final_prompt += f"\n\nإجمالي المرفقات: {' و '.join(files_summary)}\n"
        
        final_prompt += """
يرجى تقديم:
1. تقييم شامل للإجابة (النص المكتوب + ملفات PDF + ملفات Word + الصور إن وجدت)
2. نقاط القوة
3. نقاط التحسين
4. درجة مقترحة من """ + str(assignment['max_score']) + """
5. ملاحظات وتوجيهات للطالب
"""
        
        # Use OpenAI directly
        client = get_openai_client()
        if not client:
            raise HTTPException(status_code=500, detail="AI service not configured - Please add OPENAI_API_KEY")
        
        response = await client.chat.completions.create(
            model="gpt-4o",
            messages=[
                {"role": "system", "content": "أنت مساعد ذكي متخصص في تقييم واجبات الطلاب. قدم تحليلاً شاملاً ومفيداً باللغة العربية."},
                {"role": "user", "content": final_prompt}
            ],
            max_tokens=2000
        )
        analysis = response.choices[0].message.content
        
        # Update submission with AI analysis
        await db.submissions.update_one(
            {"id": submission_id},
            {"$set": {"ai_analysis": analysis}}
        )
        
        logger.info(f"Analysis completed for submission {submission_id}")
        return {
            "analysis": analysis, 
            "images_analyzed": len(image_files),
            "pdfs_analyzed": len(pdf_files),
            "word_docs_analyzed": len(word_files)
        }
    
    except Exception as e:
        logger.error(f"AI analysis failed: {str(e)}")
        raise HTTPException(status_code=500, detail=f"AI analysis failed: {str(e)}")

# ============= TEST ROUTES =============

@api_router.post("/tests")
async def create_test(test_data: TestCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can create tests")
    
    # Verify class ownership
    class_data = await db.classes.find_one({"id": test_data.class_id})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    test = Test(
        class_id=test_data.class_id,
        title=test_data.title,
        description=test_data.description,
        questions=test_data.questions,
        duration_minutes=test_data.duration_minutes,
        created_by=current_user["id"]
    )
    
    await db.tests.insert_one(test.dict())
    
    # Send push notification to students
    await notify_class_students(
        test_data.class_id,
        "اختبار جديد 📋",
        f"تم إضافة اختبار جديد: {test_data.title}",
        {"type": "new_test", "classId": test_data.class_id, "testId": test.id}
    )
    
    return test

@api_router.get("/tests/class/{class_id}")
async def get_class_tests(class_id: str, current_user: dict = Depends(get_current_user)):
    # Verify access
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    tests = await db.tests.find({"class_id": class_id}).to_list(100)
    return clean_mongo_list(tests)

@api_router.delete("/tests/{test_id}")
async def delete_test(test_id: str, current_user: dict = Depends(get_current_user)):
    """Delete a test and all its submissions (teacher only)"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can delete tests")
    
    # Verify test exists
    test = await db.tests.find_one({"id": test_id})
    if not test:
        raise HTTPException(status_code=404, detail="Test not found")
    
    # Verify teacher owns the class
    class_data = await db.classes.find_one({"id": test["class_id"]})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Delete all submissions for this test
    await db.test_submissions.delete_many({"test_id": test_id})
    
    # Delete the test
    await db.tests.delete_one({"id": test_id})
    
    logger.info(f"Test {test_id} deleted by teacher {current_user['id']}")
    return {"message": "Test deleted successfully"}

@api_router.get("/tests/{test_id}")
async def get_test(test_id: str, current_user: dict = Depends(get_current_user)):
    test = await db.tests.find_one({"id": test_id})
    if not test:
        raise HTTPException(status_code=404, detail="Test not found")
    
    return clean_mongo_doc(test)

@api_router.post("/test-submissions")
async def submit_test(submission_data: TestSubmissionCreate, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "student":
        raise HTTPException(status_code=403, detail="Only students can submit tests")
    
    # Verify test exists
    test = await db.tests.find_one({"id": submission_data.test_id})
    if not test:
        raise HTTPException(status_code=404, detail="Test not found")
    
    # Check if already submitted
    existing = await db.test_submissions.find_one({
        "test_id": submission_data.test_id,
        "student_id": current_user["id"]
    })
    if existing:
        raise HTTPException(status_code=400, detail="Already submitted")
    
    questions = test["questions"]
    total_questions = len(questions)
    
    # Separate questions by type
    auto_gradable_count = 0  # MCQ + True/False
    essay_count = 0  # Short answer + Essay
    auto_score = 0
    essay_questions_for_ai = []
    
    # Grade each question
    graded_answers = []
    for i, answer in enumerate(submission_data.answers):
        question = questions[i] if i < len(questions) else None
        if not question:
            continue
            
        answer_data = {
            "question_id": answer.get("question_id", f"q_{i}"),
            "answer": answer.get("answer", ""),
            "question_text": question.get("question", ""),
            "question_type": question.get("type", ""),
            "correct_answer": question.get("correct_answer"),
            "is_correct": None,
            "points_earned": 0,
            "ai_feedback": None
        }
        
        if question["type"] in ["mcq", "true_false"]:
            auto_gradable_count += 1
            if answer.get("answer") == question.get("correct_answer"):
                answer_data["is_correct"] = True
                answer_data["points_earned"] = 1
                auto_score += 1
            else:
                answer_data["is_correct"] = False
        elif question["type"] in ["short_answer", "essay"]:
            essay_count += 1
            essay_questions_for_ai.append({
                "index": i,
                "question": question.get("question", ""),
                "student_answer": answer.get("answer", ""),
                "correct_answer": question.get("correct_answer", "")
            })
        
        graded_answers.append(answer_data)
    
    # AI grading for essay questions
    ai_essay_scores = []
    llm_key = os.environ.get('EMERGENT_LLM_KEY')
    if essay_questions_for_ai and llm_key:
        try:
            for eq in essay_questions_for_ai:
                ai_result = await grade_essay_with_ai(
                    eq["question"],
                    eq["student_answer"],
                    eq.get("correct_answer", "")
                )
                ai_essay_scores.append(ai_result)
                
                # Update graded answer
                graded_answers[eq["index"]]["ai_feedback"] = ai_result.get("feedback")
                graded_answers[eq["index"]]["points_earned"] = ai_result.get("score", 0) / 100  # Normalize to 0-1
        except Exception as e:
            print(f"AI grading error: {e}")
    
    # Calculate final score
    # MCQ/TrueFalse: each worth equal points
    # Essay: each worth equal points, graded by AI (0-100 normalized to 0-1)
    if total_questions > 0:
        # Calculate MCQ score contribution
        mcq_score = (auto_score / auto_gradable_count * 100) if auto_gradable_count > 0 else 0
        
        # Calculate essay score contribution  
        essay_score = 0
        if essay_count > 0 and ai_essay_scores:
            essay_score = sum(s.get("score", 0) for s in ai_essay_scores) / essay_count
        
        # Weighted average based on question counts
        mcq_weight = auto_gradable_count / total_questions
        essay_weight = essay_count / total_questions
        
        final_score = int(mcq_score * mcq_weight + essay_score * essay_weight)
    else:
        final_score = 0
    
    test_submission = TestSubmission(
        test_id=submission_data.test_id,
        student_id=current_user["id"],
        answers=graded_answers,
        score=final_score
    )
    
    await db.test_submissions.insert_one(test_submission.dict())
    
    # Send push notification to student with their score
    await notify_single_user(
        current_user["id"],
        "نتيجة الاختبار 📊",
        f"حصلت على {final_score}% في اختبار: {test['title']}",
        {"type": "test_results", "classId": test["class_id"], "testId": test["id"]}
    )
    
    # Return with detailed results
    result = test_submission.dict()
    result["details"] = {
        "total_questions": total_questions,
        "auto_graded_correct": auto_score,
        "auto_graded_total": auto_gradable_count,
        "essay_questions": essay_count,
        "ai_graded": len(ai_essay_scores)
    }
    
    return result

async def grade_essay_with_ai(question: str, student_answer: str, correct_answer: str = "") -> dict:
    """Use AI to grade essay/short answer questions"""
    try:
        client = get_openai_client()
        if not client:
            return {"score": 0, "feedback": "لم يتم تكوين نظام التقييم الآلي - يرجى إضافة OPENAI_API_KEY"}
        
        prompt = f"""أنت مدرس تقوم بتصحيح إجابة طالب. قيّم الإجابة من 0 إلى 100.

السؤال: {question}

إجابة الطالب: {student_answer}

{"الإجابة النموذجية: " + correct_answer if correct_answer else ""}

قيّم الإجابة بناءً على:
1. صحة المعلومات
2. اكتمال الإجابة
3. وضوح التعبير

أعط درجة من 0 إلى 100 وملاحظة مختصرة باللغة العربية.
الرد بتنسيق JSON فقط:
{{"score": <رقم من 0-100>, "feedback": "<ملاحظة مختصرة>"}}"""

        response = await client.chat.completions.create(
            model="gpt-4o",
            messages=[
                {"role": "system", "content": "أنت مدرس متخصص في تقييم إجابات الطلاب. قم بإرجاع JSON فقط."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=500
        )
        result_text = response.choices[0].message.content.strip()
        
        # Parse JSON response
        # Clean the response if needed
        if "```json" in result_text:
            result_text = result_text.split("```json")[1].split("```")[0]
        elif "```" in result_text:
            result_text = result_text.split("```")[1].split("```")[0]
        
        result = json.loads(result_text)
        return {
            "score": min(100, max(0, int(result.get("score", 0)))),
            "feedback": result.get("feedback", "")
        }
    except Exception as e:
        print(f"AI grading error: {e}")
        return {"score": 0, "feedback": "لم يتمكن النظام من تقييم الإجابة تلقائياً"}

@api_router.get("/test-submissions/test/{test_id}")
async def get_test_submissions(test_id: str, current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can view submissions")
    
    submissions = await db.test_submissions.find({"test_id": test_id}).to_list(100)
    
    # Enrich with student info
    for sub in submissions:
        student = await db.users.find_one({"id": sub["student_id"]})
        if student:
            sub["student_name"] = student["name"]
    
    return clean_mongo_list(submissions)

# ============= STUDENT RESULTS ROUTES =============

@api_router.get("/results/student/class/{class_id}")
async def get_student_results(class_id: str, current_user: dict = Depends(get_current_user)):
    """Get all results (assignments + tests) for a student in a specific class"""
    if current_user["role"] != "student":
        raise HTTPException(status_code=403, detail="Only students can view their results")
    
    # Verify student is enrolled in class
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["id"] not in class_data.get("student_ids", []):
        raise HTTPException(status_code=403, detail="Not enrolled in this class")
    
    results = []
    
    # Get assignment submissions with scores
    assignments = await db.assignments.find({"class_id": class_id}).to_list(100)
    for assignment in assignments:
        submission = await db.submissions.find_one({
            "assignment_id": assignment["id"],
            "student_id": current_user["id"],
            "score": {"$ne": None}  # Only graded submissions
        })
        if submission:
            results.append({
                "id": submission["id"],
                "type": "assignment",
                "title": assignment["title"],
                "score": submission.get("score", 0),
                "max_score": assignment.get("max_score", 100),
                "submitted_at": submission["submitted_at"].isoformat() if isinstance(submission["submitted_at"], datetime) else submission["submitted_at"],
                "feedback": submission.get("feedback")
            })
    
    # Get test submissions with scores
    tests = await db.tests.find({"class_id": class_id}).to_list(100)
    for test in tests:
        test_submission = await db.test_submissions.find_one({
            "test_id": test["id"],
            "student_id": current_user["id"]
        })
        if test_submission and test_submission.get("score") is not None:
            results.append({
                "id": test_submission["id"],
                "type": "test",
                "title": test["title"],
                "score": test_submission.get("score", 0),
                "max_score": 100,  # Tests are percentage-based
                "submitted_at": test_submission["submitted_at"].isoformat() if isinstance(test_submission["submitted_at"], datetime) else test_submission["submitted_at"],
                "feedback": test_submission.get("feedback")
            })
    
    # Sort by submission date (most recent first)
    results.sort(key=lambda x: x["submitted_at"], reverse=True)
    
    return results

# ============= AI ASSISTANT ROUTES =============

@api_router.post("/ai/chat")
async def ai_chat(chat_data: AIChatRequest, current_user: dict = Depends(get_current_user)):
    """AI Chat assistant for students"""
    try:
        client = get_openai_client()
        if not client:
            raise HTTPException(status_code=500, detail="AI service not configured - Please add OPENAI_API_KEY")
        
        # Get class info for context
        class_data = await db.classes.find_one({"id": chat_data.class_id})
        class_context = ""
        if class_data:
            class_context = f"الفصل: {class_data.get('name', '')} - المادة: {class_data.get('subject', '')}"
        
        system_message = f"""أنت مساعد ذكي تعليمي يساعد الطلاب في دراستهم. 
{class_context}

مهامك:
1. مساعدة الطالب في فهم المفاهيم الدراسية
2. تقديم شروحات مبسطة وواضحة
3. اقتراح أفكار للمشاريع والأبحاث
4. مساعدة في الاستعداد للاختبارات
5. الإجابة على الأسئلة بلغة عربية واضحة

كن ودوداً ومشجعاً، واستخدم أمثلة عملية. لا تعطي إجابات مباشرة للواجبات بل ساعد الطالب على الفهم."""
        
        response = await client.chat.completions.create(
            model="gpt-4o",
            messages=[
                {"role": "system", "content": system_message},
                {"role": "user", "content": chat_data.message}
            ],
            max_tokens=1500
        )
        
        response_text = response.choices[0].message.content
        
        return {"response": response_text}
    
    except Exception as e:
        logger.error(f"AI chat error: {e}")
        raise HTTPException(status_code=500, detail="فشل في الاتصال بالمساعد الذكي")

# ============= REPORTS ROUTES =============

@api_router.get("/reports/class/{class_id}")
async def get_class_report(class_id: str, current_user: dict = Depends(get_current_user)):
    """Get comprehensive class report with student performance data"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can view reports")
    
    # Verify class ownership
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Get all students in the class
    student_ids = class_data.get("student_ids", [])
    students = await db.users.find({"id": {"$in": student_ids}}).to_list(100)
    
    # Get all tests for this class
    tests = await db.tests.find({"class_id": class_id}).to_list(100)
    test_ids = [t["id"] for t in tests]
    total_tests = len(tests)
    
    # Get all assignments for this class
    assignments = await db.assignments.find({"class_id": class_id}).to_list(100)
    assignment_ids = [a["id"] for a in assignments]
    total_assignments = len(assignments)
    
    # Build report for each student
    student_reports = []
    total_scores = []
    
    for student in students:
        student_id = student["id"]
        
        # Get test submissions
        test_submissions = await db.test_submissions.find({
            "test_id": {"$in": test_ids},
            "student_id": student_id
        }).to_list(100)
        
        tests_completed = len(test_submissions)
        test_scores = [s.get("score", 0) for s in test_submissions]
        avg_test_score = sum(test_scores) / len(test_scores) if test_scores else 0
        
        # Get assignment submissions
        assignment_submissions = await db.submissions.find({
            "assignment_id": {"$in": assignment_ids},
            "student_id": student_id
        }).to_list(100)
        
        assignments_submitted = len(assignment_submissions)
        
        # Calculate overall performance
        overall_score = avg_test_score
        
        # Determine performance level
        if overall_score >= 85:
            performance_level = "excellent"
        elif overall_score >= 70:
            performance_level = "good"
        elif overall_score >= 50:
            performance_level = "average"
        else:
            performance_level = "needs_improvement"
        
        total_scores.append(overall_score)
        
        student_reports.append({
            "student_id": student_id,
            "student_name": student.get("name", "غير معروف"),
            "tests_completed": tests_completed,
            "tests_total": total_tests,
            "average_score": overall_score,
            "assignments_submitted": assignments_submitted,
            "assignments_total": total_assignments,
            "performance_level": performance_level
        })
    
    # Sort students by performance (lowest first for attention)
    student_reports.sort(key=lambda x: x["average_score"])
    
    class_average = sum(total_scores) / len(total_scores) if total_scores else 0
    
    return {
        "class_name": class_data.get("name", ""),
        "total_students": len(students),
        "class_average": class_average,
        "students": student_reports,
        "ai_analysis": None,
        "recommendations": []
    }

@api_router.post("/reports/class/{class_id}/ai-analysis")
async def get_ai_analysis(class_id: str, current_user: dict = Depends(get_current_user)):
    """Get AI-powered analysis and recommendations for class performance"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can request AI analysis")
    
    # Get the report data first
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data or class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Get student data for analysis
    student_ids = class_data.get("student_ids", [])
    students = await db.users.find({"id": {"$in": student_ids}}).to_list(100)
    
    tests = await db.tests.find({"class_id": class_id}).to_list(100)
    test_ids = [t["id"] for t in tests]
    
    # Collect performance data
    performance_data = []
    for student in students:
        test_submissions = await db.test_submissions.find({
            "test_id": {"$in": test_ids},
            "student_id": student["id"]
        }).to_list(100)
        
        scores = [s.get("score", 0) for s in test_submissions]
        avg_score = sum(scores) / len(scores) if scores else 0
        
        performance_data.append({
            "name": student.get("name", ""),
            "score": round(avg_score, 1),
            "tests_done": len(test_submissions),
            "total_tests": len(tests)
        })
    
    # Prepare data summary for AI
    class_name = class_data.get("name", "")
    subject = class_data.get("subject", "")
    total_students = len(students)
    
    excellent = len([p for p in performance_data if p["score"] >= 85])
    good = len([p for p in performance_data if 70 <= p["score"] < 85])
    average = len([p for p in performance_data if 50 <= p["score"] < 70])
    weak = len([p for p in performance_data if p["score"] < 50])
    
    class_avg = sum([p["score"] for p in performance_data]) / len(performance_data) if performance_data else 0
    
    # Get AI analysis
    try:
        client = get_openai_client()
        if not client:
            raise HTTPException(status_code=500, detail="AI service not configured - Please add OPENAI_API_KEY")
        
        prompt = f"""أنت مستشار تربوي خبير. قم بتحليل بيانات أداء الطلاب التالية وقدم تقريراً شاملاً:

الفصل: {class_name}
المادة: {subject}
عدد الطلاب: {total_students}
معدل الفصل: {class_avg:.1f}%

توزيع المستويات:
- ممتاز (85%+): {excellent} طالب
- جيد جداً (70-84%): {good} طالب  
- متوسط (50-69%): {average} طالب
- يحتاج تحسين (<50%): {weak} طالب

بيانات الطلاب:
{chr(10).join([f"- {p['name']}: {p['score']}% ({p['tests_done']}/{p['total_tests']} اختبار)" for p in performance_data])}

المطلوب:
1. تحليل شامل لأداء الفصل (3-4 جمل)
2. تحديد نقاط القوة والضعف
3. تقديم 4-5 توصيات عملية للمعلم لتحسين مستوى الطلاب الضعاف

اكتب بأسلوب مهني وموجه للمعلم. استخدم اللغة العربية الفصحى."""

        response = await client.chat.completions.create(
            model="gpt-4o",
            messages=[
                {"role": "system", "content": "أنت مستشار تربوي خبير متخصص في تحليل أداء الطلاب وتقديم توصيات عملية للمعلمين."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=1500
        )
        
        response_text = response.choices[0].message.content
        
        # Parse response to extract analysis and recommendations
        lines = response_text.strip().split('\n')
        
        # Find recommendations section
        analysis_parts = []
        recommendations = []
        in_recommendations = False
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
            if 'توصي' in line or 'اقتراح' in line or 'نصائح' in line:
                in_recommendations = True
                continue
            if in_recommendations:
                # Clean up bullet points
                clean_line = line.lstrip('•-١٢٣٤٥٦٧٨٩0123456789.)').strip()
                if clean_line and len(clean_line) > 10:
                    recommendations.append(clean_line)
            else:
                if line and not line.startswith('#'):
                    analysis_parts.append(line)
        
        # If no recommendations found, take last 5 lines
        if not recommendations and len(analysis_parts) > 5:
            recommendations = analysis_parts[-5:]
            analysis_parts = analysis_parts[:-5]
        
        analysis = ' '.join(analysis_parts[:10])  # First part as analysis
        
        return {
            "ai_analysis": analysis or response_text,
            "recommendations": recommendations[:5] if recommendations else ["راجع أداء الطلاب بشكل فردي", "قدم دعماً إضافياً للطلاب المتعثرين", "نوّع في أساليب التدريس", "استخدم التقييم التكويني المستمر"]
        }
        
    except Exception as e:
        logger.error(f"AI analysis error: {e}")
        raise HTTPException(status_code=500, detail="فشل في تحليل البيانات")

# ============= MESSAGING ROUTES =============

@api_router.post("/messages")
async def send_message(message_data: MessageCreate, current_user: dict = Depends(get_current_user)):
    # Verify access to class
    class_data = await db.classes.find_one({"id": message_data.class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    message = Message(
        class_id=message_data.class_id,
        sender_id=current_user["id"],
        sender_name=current_user["name"],
        content=message_data.content
    )
    
    await db.messages.insert_one(message.dict())
    return message

@api_router.get("/messages/class/{class_id}")
async def get_class_messages(class_id: str, current_user: dict = Depends(get_current_user)):
    # Verify access
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data["student_ids"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    messages = await db.messages.find({"class_id": class_id}).sort("created_at", 1).to_list(1000)
    return clean_mongo_list(messages)

# ============= LIVE BROADCAST SYSTEM =============

# Store active WebSocket connections per class
class ConnectionManager:
    def __init__(self):
        # {class_id: {user_id: {"websocket": WebSocket, "role": str, "name": str}}}
        self.active_connections: Dict[str, Dict[str, dict]] = {}
    
    async def connect(self, websocket: WebSocket, class_id: str, user_id: str, role: str = "student", name: str = ""):
        await websocket.accept()
        if class_id not in self.active_connections:
            self.active_connections[class_id] = {}
        self.active_connections[class_id][user_id] = {
            "websocket": websocket,
            "role": role,
            "name": name
        }
        # Broadcast updated connection status to all users
        await self.broadcast_connection_status(class_id)
    
    def disconnect(self, class_id: str, user_id: str):
        if class_id in self.active_connections:
            if user_id in self.active_connections[class_id]:
                del self.active_connections[class_id][user_id]
    
    async def broadcast_connection_status(self, class_id: str):
        """Broadcast connection status to all connected users"""
        status = self.get_detailed_status(class_id)
        await self.broadcast_to_class(class_id, {
            "type": "connection_status",
            "data": status
        })
    
    async def broadcast_to_class(self, class_id: str, message: dict, exclude_user: str = None):
        if class_id in self.active_connections:
            disconnected = []
            for user_id, conn_data in self.active_connections[class_id].items():
                if exclude_user and user_id == exclude_user:
                    continue
                try:
                    await conn_data["websocket"].send_json(message)
                except Exception as e:
                    disconnected.append(user_id)
            for user_id in disconnected:
                self.disconnect(class_id, user_id)
    
    def get_connected_count(self, class_id: str) -> int:
        if class_id in self.active_connections:
            return len(self.active_connections[class_id])
        return 0
    
    def get_detailed_status(self, class_id: str) -> dict:
        """Get detailed connection status for a class"""
        if class_id not in self.active_connections:
            return {
                "total_connected": 0,
                "teachers_online": 0,
                "students_online": 0,
                "online_teachers": [],
                "online_students": []
            }
        
        teachers_online = []
        students_online = []
        
        for user_id, conn_data in self.active_connections[class_id].items():
            user_info = {"id": user_id, "name": conn_data.get("name", "مستخدم")}
            if conn_data.get("role") == "teacher":
                teachers_online.append(user_info)
            else:
                students_online.append(user_info)
        
        return {
            "total_connected": len(self.active_connections[class_id]),
            "teachers_online": len(teachers_online),
            "students_online": len(students_online),
            "online_teachers": teachers_online,
            "online_students": students_online
        }

manager = ConnectionManager()

# ============= GROUP CHAT ROUTES =============

@api_router.get("/chat/class/{class_id}")
async def get_chat_messages(class_id: str, current_user: dict = Depends(get_current_user)):
    """Get all chat messages for a class"""
    # Verify access
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data.get("student_ids", []):
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Get messages (newest first, limit 100)
    messages = await db.chat_messages.find(
        {"class_id": class_id},
        {"_id": 0}
    ).sort("created_at", -1).limit(100).to_list(100)
    
    return messages

@api_router.post("/chat/send")
async def send_chat_message(message_data: ChatMessageCreate, current_user: dict = Depends(get_current_user)):
    """Send a chat message to the class group"""
    # Verify access
    class_data = await db.classes.find_one({"id": message_data.class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if current_user["role"] == "teacher" and class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    elif current_user["role"] == "student" and current_user["id"] not in class_data.get("student_ids", []):
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Create message
    chat_message = ChatMessage(
        class_id=message_data.class_id,
        sender_id=current_user["id"],
        sender_name=current_user["name"],
        sender_role=current_user["role"],
        content=message_data.content
    )
    
    await db.chat_messages.insert_one(chat_message.dict())
    
    # Broadcast to all connected users via WebSocket
    await manager.broadcast_to_class(message_data.class_id, {
        "type": "chat_message",
        "data": chat_message.dict()
    })
    
    # Send push notification if message is from teacher
    if current_user["role"] == "teacher":
        await notify_class_students(
            message_data.class_id,
            f"رسالة من {current_user['name']} 💬",
            message_data.content[:80] + "..." if len(message_data.content) > 80 else message_data.content,
            {"type": "chat_message", "classId": message_data.class_id}
        )
    
    return clean_mongo_doc(chat_message.dict())

@api_router.delete("/chat/class/{class_id}")
async def delete_all_chat_messages(class_id: str, current_user: dict = Depends(get_current_user)):
    """Delete all chat messages for a class (teacher only)"""
    if current_user["role"] != "teacher":
        raise HTTPException(status_code=403, detail="Only teachers can delete chat")
    
    # Verify teacher owns this class
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    if class_data["teacher_id"] != current_user["id"]:
        raise HTTPException(status_code=403, detail="Access denied")
    
    # Delete all messages
    result = await db.chat_messages.delete_many({"class_id": class_id})
    
    logger.info(f"Deleted {result.deleted_count} chat messages for class {class_id}")
    return {"message": "تم حذف جميع الرسائل بنجاح", "deleted_count": result.deleted_count}

# API to send broadcast message (for teacher)
@api_router.post("/broadcast")
async def send_broadcast(
    message: dict,
    credentials: HTTPAuthorizationCredentials = Depends(security)
):
    user = await get_current_user(credentials)
    if user['role'] != 'teacher':
        raise HTTPException(status_code=403, detail="Only teachers can broadcast")
    
    class_id = message.get('class_id')
    content_type = message.get('content_type', 'text')
    content = message.get('content', '')
    title = message.get('title', '')
    
    # Verify teacher owns this class
    class_data = await db.classes.find_one({"id": class_id, "teacher_id": user['id']}, {"_id": 0})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found or not authorized")
    
    # Create broadcast record
    broadcast = {
        "id": str(uuid.uuid4()),
        "class_id": class_id,
        "teacher_id": user['id'],
        "teacher_name": user['name'],
        "content_type": content_type,
        "content": content,
        "title": title,
        "created_at": datetime.utcnow().isoformat()
    }
    
    # Save to database
    await db.broadcasts.insert_one(broadcast.copy())
    
    # Broadcast to all connected students in real-time
    await manager.broadcast_to_class(class_id, {
        "type": "broadcast",
        "data": broadcast
    })
    
    # Send push notification to students not connected via WebSocket
    await notify_class_students(
        class_id,
        "رسالة من المعلم 📢",
        content[:100] + "..." if len(content) > 100 else content,
        {"type": "broadcast", "classId": class_id}
    )
    
    return {"message": "Broadcast sent successfully", "broadcast": broadcast, "recipients": manager.get_connected_count(class_id)}

# API to get broadcast history for a class
@api_router.get("/broadcasts/class/{class_id}")
async def get_broadcasts(
    class_id: str,
    credentials: HTTPAuthorizationCredentials = Depends(security)
):
    user = await get_current_user(credentials)
    
    # Verify user has access to this class
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    # Check if user is teacher or student of this class
    if user['role'] == 'teacher' and class_data['teacher_id'] != user['id']:
        raise HTTPException(status_code=403, detail="Not authorized")
    if user['role'] == 'student' and user['id'] not in class_data.get('student_ids', []):
        raise HTTPException(status_code=403, detail="Not enrolled in this class")
    
    broadcasts = await db.broadcasts.find(
        {"class_id": class_id},
        {"_id": 0}
    ).sort("created_at", -1).limit(50).to_list(50)
    
    return broadcasts

# API to get connected users count
@api_router.get("/broadcast/status/{class_id}")
async def get_broadcast_status(
    class_id: str,
    credentials: HTTPAuthorizationCredentials = Depends(security)
):
    user = await get_current_user(credentials)
    
    # Get class data to know total students
    class_data = await db.classes.find_one({"id": class_id})
    if not class_data:
        raise HTTPException(status_code=404, detail="Class not found")
    
    total_students = len(class_data.get("student_ids", []))
    detailed_status = manager.get_detailed_status(class_id)
    
    # Get names of offline students
    online_student_ids = [s["id"] for s in detailed_status["online_students"]]
    offline_students = []
    
    for student_id in class_data.get("student_ids", []):
        if student_id not in online_student_ids:
            student = await db.users.find_one({"id": student_id})
            if student:
                offline_students.append({"id": student_id, "name": student.get("name", "طالب")})
    
    return {
        "class_id": class_id,
        "connected_users": detailed_status["total_connected"],
        "teachers_online": detailed_status["teachers_online"],
        "students_online": detailed_status["students_online"],
        "students_offline": len(offline_students),
        "total_students": total_students,
        "online_teachers_list": detailed_status["online_teachers"],
        "online_students_list": detailed_status["online_students"],
        "offline_students_list": offline_students
    }

# Download source code endpoint
@api_router.get("/download/source-code")
async def download_source_code():
    file_path = "/app/backend/hessa-alanazi-educational-app.zip"
    if os.path.exists(file_path):
        return FileResponse(
            file_path,
            media_type="application/zip",
            filename="hessa-alanazi-educational-app.zip"
        )
    return {"error": "File not found"}

# Include the router in the main app
app.include_router(api_router)

# WebSocket endpoint for real-time connection (must be on app, not router)
@app.websocket("/ws/{class_id}/{user_id}")
async def websocket_endpoint(websocket: WebSocket, class_id: str, user_id: str):
    # Get user info
    user = await db.users.find_one({"id": user_id})
    role = user.get("role", "student") if user else "student"
    name = user.get("name", "مستخدم") if user else "مستخدم"
    
    await manager.connect(websocket, class_id, user_id, role, name)
    try:
        while True:
            data = await websocket.receive_text()
            # Handle incoming messages if needed
    except WebSocketDisconnect:
        manager.disconnect(class_id, user_id)
        # Broadcast updated status after disconnect
        await manager.broadcast_connection_status(class_id)
    except Exception:
        manager.disconnect(class_id, user_id)
        await manager.broadcast_connection_status(class_id)

app.add_middleware(
    CORSMiddleware,
    allow_credentials=True,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

@app.on_event("shutdown")
async def shutdown_db_client():
    client.close()
