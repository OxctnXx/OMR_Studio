import json
import hashlib
import os
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    send_from_directory,
    url_for,
)
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from reportlab.lib.utils import ImageReader
from flask_login import (
    LoginManager,
    UserMixin,
    current_user,
    login_required,
    login_user,
    logout_user,
)
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from werkzeug.security import check_password_hash
from functools import wraps

from database import (
    admin_update_user,
    create_exam,
    create_template,
    create_user,
    delete_record,
    delete_records,
    delete_user,
    format_record_timestamp,
    get_all_records_admin,
    get_all_users,
    get_duplicate_records,
    get_duplicate_records_by_hash,
    get_db_connection,
    get_exam,
    get_record_by_id,
    get_records_by_exam_id,
    get_exam_score_distribution,
    get_exam_statistics,
    get_exam_summary,
    get_template,
    get_template_by_name,
    get_user_by_id,
    get_user_by_student_id,
    get_user_records_for_account,
    init_db,
    list_exams,
    list_templates,
    parse_json_field,
    save_recognition_record,
    update_exam,
    update_objective_score,
    update_record_objective_answers,
    update_record_student_info,
    update_subjective_grading,
    update_template,
    update_user_info,
    update_user_password,
    upsert_student_account,
)
from omr_engine import (
    build_default_template_config,
    load_file_as_page,
    process_submission,
    save_image_path,
)
from template_builder import build_omr_template, normalize_layout_config, normalize_option_labels


BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
RESULT_DIR = BASE_DIR / "results"
STATIC_DIR = BASE_DIR / "static"
GENERATED_DIR = STATIC_DIR / "generated"
REPORT_FONT_NAME = "OMRReportFont"
REPORT_FONT_BOLD_NAME = "OMRReportFontBold"
REPORT_TTF_CANDIDATES = [
    (BASE_DIR / "malgun.ttf", BASE_DIR / "malgunbd.ttf"),
    (STATIC_DIR / "fonts" / "malgun.ttf", STATIC_DIR / "fonts" / "malgunbd.ttf"),
    (Path("C:/Windows/Fonts/malgun.ttf"), Path("C:/Windows/Fonts/malgunbd.ttf")),
]
REPORT_CID_FONT_CANDIDATES = ["HYGothic-Medium", "HYSMyeongJo-Medium"]
DEFAULT_TEMPLATE_NAME = "OMR 종합설계 답안지"
DEFAULT_TEMPLATE_FILE = BASE_DIR / "OMR 종합설계 답안지.pdf"
DEFAULT_TEMPLATE_PREVIEW_REL = "generated/default_template_preview.png"
SUPER_ADMIN_STUDENT_ID = "admin001"

for directory in [UPLOAD_DIR, RESULT_DIR, GENERATED_DIR]:
    directory.mkdir(parents=True, exist_ok=True)


app = Flask(__name__)
app.config["SECRET_KEY"] = "secure-key-2026-template-upgrade"
app.config["UPLOAD_FOLDER"] = str(UPLOAD_DIR)
app.config["RESULTS_FOLDER"] = str(RESULT_DIR)
app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024


login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "로그인이 필요합니다."
login_manager.login_message_category = "error"


class User(UserMixin):
    def __init__(self, row):
        self.id = str(row["id"])
        self.student_id = row["student_id"]
        self.name = row["name"]
        self.role = row["role"]
        self.department = row["department"] if "department" in row.keys() else ""


@login_manager.user_loader
def load_user(user_id):
    row = get_user_by_id(user_id)
    return User(row) if row else None


def admin_required(view_func):
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if not current_user.is_authenticated or current_user.role != "admin":
            flash("관리자만 접근할 수 있습니다.", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapper


def student_required(view_func):
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if not current_user.is_authenticated or current_user.role != "user":
            flash("학생 계정으로 로그인해 주세요.", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapper


def _register_ttf_font(font_name, font_path):
    try:
        pdfmetrics.getFont(font_name)
    except KeyError:
        pdfmetrics.registerFont(TTFont(font_name, str(font_path)))


def get_report_pdf_fonts():
    for regular_path, bold_path in REPORT_TTF_CANDIDATES:
        if not regular_path.exists():
            continue
        _register_ttf_font(REPORT_FONT_NAME, regular_path)
        if bold_path.exists():
            _register_ttf_font(REPORT_FONT_BOLD_NAME, bold_path)
            return REPORT_FONT_NAME, REPORT_FONT_BOLD_NAME
        return REPORT_FONT_NAME, REPORT_FONT_NAME

    for cid_font_name in REPORT_CID_FONT_CANDIDATES:
        try:
            pdfmetrics.getFont(cid_font_name)
        except KeyError:
            try:
                pdfmetrics.registerFont(UnicodeCIDFont(cid_font_name))
            except Exception:
                continue
        return cid_font_name, cid_font_name

    return "Helvetica", "Helvetica-Bold"


def allowed_file(filename):
    return Path(filename).suffix.lower() in {".png", ".jpg", ".jpeg", ".bmp", ".pdf"}


def relative_from_base(path_obj):
    return str(path_obj.relative_to(BASE_DIR)).replace("\\", "/")


def parse_answer_key_input(raw_text, question_count, option_labels=None):
    normalized = (raw_text or "").strip().upper()
    normalized = normalized.replace(" ", "").replace("\n", "").replace("\r", "")
    if not normalized:
        raise ValueError("정답을 입력해 주세요.")

    if any(separator in normalized for separator in [",", ";", "|", "/"]):
        tokens = [token for token in re_split_answers(normalized) if token]
    else:
        tokens = list(normalized)

    option_labels = [str(label).strip().upper() for label in (option_labels or ["1", "2", "3", "4", "5"])]
    option_lookup = {label: label for label in option_labels}
    alpha_lookup = {chr(ord("A") + index): label for index, label in enumerate(option_labels)}
    numeric_lookup = {str(index + 1): label for index, label in enumerate(option_labels)}

    converted = []
    for token in tokens:
        token = token.strip().upper()
        converted.append(option_lookup.get(token) or alpha_lookup.get(token) or numeric_lookup.get(token) or token)

    if len(converted) != question_count:
        raise ValueError(f"객관식 문항 수({question_count})와 정답 개수({len(converted)})가 일치하지 않습니다.")

    invalid = [token for token in converted if token not in option_labels]
    if invalid:
        raise ValueError(f"정답은 설정한 선택항({', '.join(option_labels)}) 안에서만 입력할 수 있습니다.")

    return {index + 1: token for index, token in enumerate(converted)}


def re_split_answers(text):
    for separator in [",", ";", "|", "/"]:
        text = text.replace(separator, " ")
    return text.split()


def parse_answer_key_json(raw_json):
    data = json.loads(raw_json)
    return {int(key): str(value) for key, value in data.items()}


def format_answer_key_preview(answer_key_json, question_count=12):
    answer_key = parse_answer_key_json(answer_key_json)
    ordered = [answer_key[index] for index in sorted(answer_key.keys())]
    preview = "".join(ordered[:question_count])
    if len(ordered) > question_count:
        preview += "..."
    return preview


def exam_view_model(row):
    data = dict(row)
    answer_key = parse_answer_key_json(row["answer_key_json"])
    template_config = {}
    if "config_json" in row.keys() and row["config_json"]:
        try:
            template_config = json.loads(row["config_json"])
        except (TypeError, json.JSONDecodeError):
            template_config = {}
    settings = template_config.get("template_settings", {})
    option_labels = settings.get("option_labels") or ["1", "2", "3", "4", "5"]
    data["answer_key_preview"] = format_answer_key_preview(row["answer_key_json"])
    data["answer_key_length"] = len(answer_key)
    data["answer_key_text"] = ",".join(answer_key[index] for index in sorted(answer_key.keys()))
    data["objective_count"] = int(settings.get("objective_count") or row["question_count"])
    data["subjective_count"] = int(settings.get("subjective_count") or 0)
    data["option_labels"] = option_labels
    data["option_labels_text"] = ",".join(option_labels)
    data["option_count"] = int(settings.get("option_count") or len(option_labels))
    data["option_mode"] = settings.get("option_mode") or "numeric"
    data["page_count"] = int(settings.get("page_count") or len(template_config.get("pages", [])) or 1)
    data["layout"] = normalize_layout_config(settings.get("layout", {}))
    return data


def template_view_model(row):
    data = dict(row)
    data["config"] = json.loads(row["config_json"])
    data["preview_url"] = url_for("static", filename=row["preview_image"])
    preview_dir = str(Path(row["preview_image"]).parent).replace("\\", "/")
    data["preview_urls"] = []
    for page_image in data["config"].get("preview_images", []):
        filename = f"{preview_dir}/{page_image}" if preview_dir != "." else page_image
        data["preview_urls"].append(url_for("static", filename=filename))
    if not data["preview_urls"]:
        data["preview_urls"] = [data["preview_url"]]
    source_path = BASE_DIR / row["source_filename"]
    data["pdf_url"] = url_for("download_template_pdf", template_id=row["id"]) if source_path.exists() else ""
    return data


def file_sha256(path_obj):
    digest = hashlib.sha256()
    with open(path_obj, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def create_generated_template(title, objective_count, subjective_count, option_labels, layout_config=None):
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    safe_title = "".join(ch if ch.isalnum() else "_" for ch in (title or "omr"))[:40].strip("_") or "omr"
    basename = f"omr_{timestamp}_{safe_title}"
    artifact = build_omr_template(
        GENERATED_DIR,
        title,
        objective_count,
        subjective_count,
        option_labels,
        basename,
        layout_config=layout_config,
    )
    source_rel = relative_from_base(artifact["pdf_path"])
    preview_rel = relative_from_base(artifact["preview_path"]).replace("static/", "", 1)
    template_name = f"{title or 'OMR'} 양식 {timestamp}"
    template_id = create_template(
        template_name,
        source_rel,
        preview_rel,
        artifact["page_width"],
        artifact["page_height"],
        json.dumps(artifact["config"], ensure_ascii=False),
    )
    return get_template(template_id)


def _form_float(name, default):
    value = request.form.get(name, default)
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def layout_config_from_form():
    return normalize_layout_config(
        {
            "objective_area": {
                "x": _form_float("objective_x", 6),
                "y": _form_float("objective_y", 25),
                "w": _form_float("objective_w", 88),
                "h": _form_float("objective_h", 49),
            },
            "subjective_area": {
                "x": _form_float("subjective_x", 6),
                "y": _form_float("subjective_y", 76),
                "w": _form_float("subjective_w", 88),
                "h": _form_float("subjective_h", 17),
            },
            "subjective_box_height": request.form.get("subjective_box_height", 44),
        }
    )


def duplicate_record_payload(row):
    view = record_view_model(row)
    fields = view["ocr"].get("fields", {})
    return {
        "record_id": view["id"],
        "exam_id": view.get("exam_id"),
        "exam_title": view.get("exam_title") or view.get("subject"),
        "student_id": fields.get("student_id") or view.get("student_id") or "",
        "student_name": fields.get("name") or view.get("name") or "",
        "department": fields.get("department") or view.get("department") or "",
        "grade": fields.get("grade") or view.get("grade") or "",
        "score": view.get("score"),
        "total_score": view.get("total_score"),
        "created_at": view.get("created_at_display"),
        "original_image": view.get("original_url"),
        "annotated_image": view.get("annotated_url"),
        "choice_image": view.get("choice_url"),
        "sheet_image": (view.get("sheet_images") or [{}])[0].get("url", ""),
    }


def record_view_model(row):
    data = dict(row)
    data["created_at_display"] = format_record_timestamp(row)
    data["answers"] = parse_json_field(row, "answers_json", {})
    data["ocr"] = parse_json_field(row, "ocr_json", {})
    data["subjective_images"] = parse_json_field(row, "sa_images", [])
    for item in data["subjective_images"]:
        if item.get("file"):
            item["url"] = url_for("result_file", filename=item["file"])
    data["subjective_results"] = parse_json_field(row, "sa_result", {})
    data["field_images"] = data["ocr"].get("field_images", [])
    data["sheet_images"] = data["ocr"].get("sheet_images", [])
    for item in data["sheet_images"]:
        if item.get("file"):
            item["url"] = url_for("result_file", filename=item["file"])
    data["annotated_url"] = url_for("result_file", filename=row["annotated_image"]) if row["annotated_image"] else ""
    data["original_url"] = url_for("uploaded_file", filename=row["original_image"]) if row["original_image"] else ""
    data["source_url"] = url_for("uploaded_file", filename=row["source_filename"]) if row["source_filename"] else ""
    data["choice_url"] = url_for("result_file", filename=row["cropped_choice_image"]) if row["cropped_choice_image"] else ""
    if "answer_key_json" in row.keys() and row["answer_key_json"]:
        data["answer_key"] = parse_answer_key_json(row["answer_key_json"])
        data["answer_rows"] = build_answer_rows(data["answers"], data["answer_key"])
    return data


def normalize_answer_payload(answer_map):
    normalized = {}
    for key, value in (answer_map or {}).items():
        try:
            normalized[int(key)] = value
        except (TypeError, ValueError):
            continue
    return normalized


def build_answer_rows(student_answers, answer_key):
    student_lookup = normalize_answer_payload(student_answers)
    answer_lookup = normalize_answer_payload(answer_key)
    rows = []
    for question_number in sorted(answer_lookup.keys()):
        student_answer = student_lookup.get(question_number)
        correct_answer = answer_lookup.get(question_number)
        if student_answer in {None, ""}:
            status = "unanswered"
        elif str(student_answer) == str(correct_answer):
            status = "correct"
        else:
            status = "wrong"
        rows.append(
            {
                "question_number": question_number,
                "student_answer": "오답처리" if student_answer == "__MANUAL_WRONG__" else student_answer or "",
                "correct_answer": correct_answer or "",
                "status": status,
            }
        )
    return rows


def safe_filename_part(value, fallback="report"):
    cleaned = "".join(ch if ch.isalnum() else "_" for ch in str(value or "").strip())
    cleaned = "_".join(part for part in cleaned.split("_") if part)
    return (cleaned[:80] or fallback).strip("_") or fallback


def is_blank_cell(value):
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def text_cell(value):
    if is_blank_cell(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def float_cell(value):
    if is_blank_cell(value):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def int_cell(value):
    number = float_cell(value)
    if number is None:
        return None
    return int(number)


def first_row_value(row, *names):
    for name in names:
        if name in row and not is_blank_cell(row.get(name)):
            return row.get(name)
    return None


def normalize_grading_status(value, default="ungraded"):
    text = text_cell(value).lower().replace(" ", "")
    if not text:
        return default
    correct_values = {"correct", "right", "o", "1", "true", "정답", "맞음", "맞음처리"}
    wrong_values = {"wrong", "incorrect", "x", "0", "false", "오답", "틀림", "틀림처리"}
    unanswered_values = {"unanswered", "blank", "empty", "미응답", "무응답", "공란"}
    ungraded_values = {"ungraded", "pending", "미채점", "보류"}
    if text in correct_values:
        return "correct"
    if text in wrong_values:
        return "wrong"
    if text in unanswered_values:
        return "unanswered"
    if text in ungraded_values:
        return "ungraded"
    return default


def status_label(status):
    return {
        "correct": "정답",
        "wrong": "오답",
        "unanswered": "미응답",
        "ungraded": "미채점",
    }.get(status or "", status or "-")


def display_fields(view):
    fields = view.get("ocr", {}).get("fields", {}) or {}
    return {
        "name": fields.get("name") or view.get("name") or "",
        "student_id": fields.get("student_id") or view.get("student_id") or "",
        "department": fields.get("department") or view.get("department") or "",
        "grade": fields.get("grade") or view.get("grade") or "",
    }


def record_views_for_export(rows):
    views = []
    answer_key_cache = {}
    for row in rows:
        view = record_view_model(row)
        exam_id = view.get("exam_id")
        if exam_id:
            if exam_id not in answer_key_cache:
                exam_row = get_exam(exam_id)
                answer_key_cache[exam_id] = (
                    parse_answer_key_json(exam_row["answer_key_json"])
                    if exam_row and exam_row.get("answer_key_json")
                    else {}
                )
            view["answer_key"] = answer_key_cache[exam_id]
            view["answer_rows"] = build_answer_rows(view["answers"], view["answer_key"])
        views.append(view)
    return views


def summarize_record_views(views):
    scores = [float(view.get("total_score") or 0) for view in views]
    student_keys = {
        display_fields(view).get("student_id") or f"record:{view.get('id')}"
        for view in views
    }
    count = len(views)
    return {
        "count": count,
        "student_count": len(student_keys),
        "avg_score": round(sum(scores) / count, 1) if count else 0,
        "max_score": round(max(scores), 1) if scores else 0,
        "min_score": round(min(scores), 1) if scores else 0,
        "avg_objective_score": round(sum(float(view.get("score") or 0) for view in views) / count, 1) if count else 0,
        "avg_subjective_score": round(sum(float(view.get("objective_score") or 0) for view in views) / count, 1) if count else 0,
        "avg_unanswered": round(sum(float(view.get("unanswered") or 0) for view in views) / count, 1) if count else 0,
    }


def subjective_question_numbers(views):
    question_numbers = set()
    for view in views:
        for item in view.get("subjective_images") or []:
            try:
                question_numbers.add(int(item.get("question_number")))
            except (TypeError, ValueError):
                continue
        for key in (view.get("subjective_results") or {}).keys():
            try:
                question_numbers.add(int(key))
            except (TypeError, ValueError):
                continue
    return sorted(question_numbers)


def apply_excel_sheet_style(writer, sheet_name, dropdowns=None):
    worksheet = writer.sheets[sheet_name]
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    header_fill = PatternFill("solid", fgColor="EAF2FF")
    header_font = Font(bold=True, color="17385D")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for column_cells in worksheet.columns:
        letter = column_cells[0].column_letter
        max_length = max(len(str(cell.value or "")) for cell in column_cells)
        worksheet.column_dimensions[letter].width = min(max(max_length + 2, 12), 42)
    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for dropdown in dropdowns or []:
        column_name, values = dropdown
        headers = [cell.value for cell in worksheet[1]]
        if column_name not in headers:
            continue
        column_letter = worksheet.cell(row=1, column=headers.index(column_name) + 1).column_letter
        validation = DataValidation(type="list", formula1=f'"{",".join(values)}"', allow_blank=True)
        worksheet.add_data_validation(validation)
        validation.add(f"{column_letter}2:{column_letter}5000")


def set_excel_header_labels(writer, sheet_name, labels):
    worksheet = writer.sheets[sheet_name]
    for index, label in enumerate(labels, start=1):
        worksheet.cell(row=1, column=index).value = label


def build_grading_workbook(views, exam=None, scope_label="채점 현황"):
    summary = summarize_record_views(views)
    exam_title = (exam["title"] if exam else None) or (views[0].get("exam_title") if views else scope_label)
    exported_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    summary_rows = [
        {"항목": "시험명", "값": exam_title or scope_label},
        {"항목": "시험 ID", "값": exam["id"] if exam else (views[0].get("exam_id") if views else "")},
        {"항목": "템플릿", "값": (exam["template_label"] if exam and "template_label" in exam.keys() else "") or (views[0].get("template_name") if views else "")},
        {"항목": "채점 건수", "값": summary["count"]},
        {"항목": "응시 학생", "값": summary["student_count"]},
        {"항목": "평균 총점", "값": summary["avg_score"]},
        {"항목": "최고점", "값": summary["max_score"]},
        {"항목": "최저점", "값": summary["min_score"]},
        {"항목": "평균 객관식 점수", "값": summary["avg_objective_score"]},
        {"항목": "평균 주관식 점수", "값": summary["avg_subjective_score"]},
        {"항목": "평균 미응답", "값": summary["avg_unanswered"]},
        {"항목": "내보낸 시각", "값": exported_at},
    ]

    record_columns = [
        "Record ID",
        "Exam ID",
        "시험명",
        "생성일",
        "원본 파일",
        "학생이름",
        "수정사항",
        "학번",
        "수정사항.1",
        "전공",
        "수정사항.2",
        "학년",
        "수정사항.3",
        "객관식 문항",
        "정답 수",
        "오답 수",
        "미응답 수",
        "객관식 점수",
        "주관식 점수",
        "수정사항.4",
        "최종 점수",
        "검토 메모",
    ]
    record_display_headers = [
        "Record ID",
        "Exam ID",
        "시험명",
        "생성일",
        "원본 파일",
        "학생이름",
        "수정사항",
        "학번",
        "수정사항",
        "전공",
        "수정사항",
        "학년",
        "수정사항",
        "객관식 문항",
        "정답 수",
        "오답 수",
        "미응답 수",
        "객관식 점수",
        "주관식 점수",
        "수정사항",
        "최종 점수",
        "검토 메모",
    ]
    record_rows = []
    objective_rows = []
    subjective_rows = []

    for view in views:
        fields = display_fields(view)
        record_rows.append(
            {
                "Record ID": view.get("id"),
                "Exam ID": view.get("exam_id"),
                "시험명": view.get("exam_title") or view.get("subject"),
                "생성일": view.get("created_at_display"),
                "원본 파일": view.get("source_filename") or view.get("original_image"),
                "학생이름": fields["name"],
                "수정사항": "",
                "학번": fields["student_id"],
                "수정사항.1": "",
                "전공": fields["department"],
                "수정사항.2": "",
                "학년": fields["grade"],
                "수정사항.3": "",
                "객관식 문항": view.get("total"),
                "정답 수": view.get("correct"),
                "오답 수": view.get("wrong"),
                "미응답 수": view.get("unanswered"),
                "객관식 점수": view.get("score"),
                "주관식 점수": view.get("objective_score"),
                "수정사항.4": "",
                "최종 점수": view.get("total_score"),
                "검토 메모": "",
            }
        )

        for answer_row in view.get("answer_rows") or []:
            objective_rows.append(
                {
                    "Record ID": view.get("id"),
                    "학번": fields["student_id"],
                    "이름": fields["name"],
                    "문항": answer_row.get("question_number"),
                    "정답": answer_row.get("correct_answer"),
                    "인식 답안": answer_row.get("student_answer"),
                    "수정 답안": "",
                    "현재 상태": status_label(answer_row.get("status")),
                    "수동 상태": "",
                    "메모": "",
                }
            )

        subjective_results = view.get("subjective_results") or {}
        subjective_images = {
            str(item.get("question_number")): item
            for item in view.get("subjective_images") or []
            if item.get("question_number")
        }
        for question_number in subjective_question_numbers([view]):
            key = str(question_number)
            result = subjective_results.get(key) or {}
            image_item = subjective_images.get(key) or {}
            subjective_rows.append(
                {
                    "Record ID": view.get("id"),
                    "학번": fields["student_id"],
                    "이름": fields["name"],
                    "문항": question_number,
                    "답안 이미지": image_item.get("file") or "",
                    "현재 상태": status_label(result.get("status") or "ungraded"),
                    "현재 점수": result.get("score") or 0,
                    "수정 상태": "",
                    "수정 점수": "",
                    "코멘트": result.get("comment") or "",
                }
            )

    instruction_rows = [
        {"사용 방법": "Records 시트는 '학생이름 | 수정사항 | 학번 | 수정사항 | 전공 | 수정사항 | 학년 | 수정사항'처럼 인식값 바로 오른쪽 수정사항 칸에 값을 입력하는 구조입니다."},
        {"사용 방법": "Records 시트의 주관식 점수 오른쪽 '수정사항'은 문항별 입력이 어려울 때만 사용하세요. Subjective Grading 시트의 문항별 점수가 우선 적용됩니다."},
        {"사용 방법": "Objective Grading 시트에서는 '수정 답안'을 입력하거나 '수동 상태'에 correct/wrong/unanswered를 선택해 객관식 재채점이 가능합니다."},
        {"사용 방법": "Subjective Grading 시트에서는 '수정 점수'와 필요 시 '수정 상태(correct/wrong/ungraded)'를 입력합니다."},
        {"사용 방법": "Record ID와 Exam ID는 시스템 적용 기준이므로 수정하지 마세요."},
    ]

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Exam Summary", index=False)
        pd.DataFrame(record_rows, columns=record_columns).to_excel(writer, sheet_name="Records", index=False)
        pd.DataFrame(objective_rows).to_excel(writer, sheet_name="Objective Grading", index=False)
        pd.DataFrame(subjective_rows).to_excel(writer, sheet_name="Subjective Grading", index=False)
        pd.DataFrame(instruction_rows).to_excel(writer, sheet_name="Instructions", index=False)

        apply_excel_sheet_style(writer, "Exam Summary")
        apply_excel_sheet_style(writer, "Records")
        set_excel_header_labels(writer, "Records", record_display_headers)
        apply_excel_sheet_style(
            writer,
            "Objective Grading",
            dropdowns=[("수동 상태", ["correct", "wrong", "unanswered"])],
        )
        apply_excel_sheet_style(
            writer,
            "Subjective Grading",
            dropdowns=[("수정 상태", ["correct", "wrong", "ungraded"])],
        )
        apply_excel_sheet_style(writer, "Instructions")

    output.seek(0)
    return output


def draw_wrapped_text(pdf, text, x, y, max_width, font_name, font_size, line_height=14):
    pdf.setFont(font_name, font_size)
    words = str(text or "").replace("\n", " ").split(" ")
    lines = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip()
        if pdf.stringWidth(candidate, font_name, font_size) <= max_width:
            current = candidate
            continue
        if current:
            lines.append(current)
        current = word
        while pdf.stringWidth(current, font_name, font_size) > max_width and len(current) > 1:
            cut = len(current)
            while cut > 1 and pdf.stringWidth(current[:cut], font_name, font_size) > max_width:
                cut -= 1
            lines.append(current[:cut])
            current = current[cut:]
    if current:
        lines.append(current)
    for line in lines or [""]:
        pdf.drawString(x, y, line)
        y -= line_height
    return y


def new_pdf_page(pdf, body_font):
    pdf.showPage()
    pdf.setFont(body_font, 10)
    return A4[1] - 48


def ensure_pdf_space(pdf, y, needed, body_font):
    if y - needed < 48:
        return new_pdf_page(pdf, body_font)
    return y


def draw_pdf_image(pdf, image_path, x, y, max_width, max_height, body_font):
    if not image_path.exists():
        return draw_wrapped_text(pdf, f"이미지 파일 없음: {image_path.name}", x, y, max_width, body_font, 9, 12)
    try:
        image = ImageReader(str(image_path))
        image_width, image_height = image.getSize()
        scale = min(max_width / image_width, max_height / image_height, 1)
        draw_width = image_width * scale
        draw_height = image_height * scale
        y = ensure_pdf_space(pdf, y, draw_height + 10, body_font)
        pdf.drawImage(image, x, y - draw_height, width=draw_width, height=draw_height, preserveAspectRatio=True, mask="auto")
        return y - draw_height - 12
    except Exception as exc:
        return draw_wrapped_text(pdf, f"이미지 삽입 실패: {image_path.name} ({exc})", x, y, max_width, body_font, 9, 12)


def build_grading_pdf(views, exam=None, scope_label="채점 현황"):
    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    body_font, bold_font = get_report_pdf_fonts()
    width, height = A4
    y = height - 48
    summary = summarize_record_views(views)
    exam_title = (exam["title"] if exam else None) or (views[0].get("exam_title") if views else scope_label)

    pdf.setFont(bold_font, 17)
    y = draw_wrapped_text(pdf, f"{exam_title or scope_label} 채점 현황 리포트", 48, y, width - 96, bold_font, 17, 22)
    y -= 6
    pdf.setFont(body_font, 10)
    header_lines = [
        f"내보낸 시각: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        f"채점 건수: {summary['count']}건 / 응시 학생: {summary['student_count']}명",
        f"평균 총점: {summary['avg_score']} / 최고: {summary['max_score']} / 최저: {summary['min_score']}",
        f"평균 객관식: {summary['avg_objective_score']} / 평균 주관식: {summary['avg_subjective_score']} / 평균 미응답: {summary['avg_unanswered']}",
    ]
    for line in header_lines:
        pdf.drawString(48, y, line)
        y -= 15
    y -= 10

    for index, view in enumerate(views, start=1):
        y = ensure_pdf_space(pdf, y, 150, body_font)
        fields = display_fields(view)
        pdf.setFont(bold_font, 13)
        y = draw_wrapped_text(pdf, f"{index}. {fields['name'] or '-'} ({fields['student_id'] or '-'})", 48, y, width - 96, bold_font, 13, 17)
        pdf.setFont(body_font, 9)
        info_lines = [
            f"Record ID: {view.get('id')} / 생성일: {view.get('created_at_display')}",
            f"시험: {view.get('exam_title') or view.get('subject')} / 템플릿: {view.get('template_name') or '-'}",
            f"학과: {fields['department'] or '-'} / 학년: {fields['grade'] or '-'}",
            f"객관식 점수: {view.get('score')} (정답 {view.get('correct')}, 오답 {view.get('wrong')}, 미응답 {view.get('unanswered')})",
            f"주관식 점수: {view.get('objective_score')} / 최종 점수: {view.get('total_score')}",
            f"원본 파일: {view.get('source_filename') or view.get('original_image') or '-'}",
        ]
        for line in info_lines:
            y = draw_wrapped_text(pdf, line, 56, y, width - 112, body_font, 9, 12)
        y -= 4

        answer_rows = view.get("answer_rows") or []
        if answer_rows:
            y = ensure_pdf_space(pdf, y, 40, body_font)
            pdf.setFont(bold_font, 10)
            pdf.drawString(56, y, "객관식 답안")
            y -= 14
            pdf.setFont(body_font, 8)
            col_width = (width - 112) / 3
            for answer_index, row in enumerate(answer_rows):
                if answer_index % 3 == 0:
                    y = ensure_pdf_space(pdf, y, 12, body_font)
                x = 56 + (answer_index % 3) * col_width
                text = (
                    f"Q{int(row.get('question_number')):02d}: "
                    f"{row.get('student_answer') or '-'} / 정답 {row.get('correct_answer') or '-'} "
                    f"({status_label(row.get('status'))})"
                )
                pdf.drawString(x, y, text[:48])
                if answer_index % 3 == 2:
                    y -= 11
            if len(answer_rows) % 3:
                y -= 11
            y -= 6

        subjective_images = view.get("subjective_images") or []
        subjective_results = view.get("subjective_results") or {}
        if subjective_images or subjective_results:
            y = ensure_pdf_space(pdf, y, 50, body_font)
            pdf.setFont(bold_font, 10)
            pdf.drawString(56, y, "주관식 답안 작성 영역")
            y -= 15
            for question_number in subjective_question_numbers([view]):
                key = str(question_number)
                image_item = next(
                    (item for item in subjective_images if str(item.get("question_number")) == key),
                    {},
                )
                result = subjective_results.get(key) or {}
                y = ensure_pdf_space(pdf, y, 42, body_font)
                pdf.setFont(bold_font, 9)
                pdf.drawString(
                    60,
                    y,
                    f"Q{question_number}: {status_label(result.get('status') or 'ungraded')} / {result.get('score') or 0}점",
                )
                y -= 12
                if result.get("comment"):
                    y = draw_wrapped_text(pdf, f"코멘트: {result.get('comment')}", 64, y, width - 128, body_font, 8, 11)
                if image_item.get("file"):
                    y = draw_pdf_image(pdf, RESULT_DIR / image_item["file"], 64, y, width - 128, 150, body_font)
                else:
                    y = draw_wrapped_text(pdf, "저장된 주관식 답안 이미지가 없습니다.", 64, y, width - 128, body_font, 8, 11)
            y -= 4

        pdf.setStrokeColorRGB(0.86, 0.9, 0.94)
        pdf.line(48, y, width - 48, y)
        y -= 18

    pdf.save()
    payload = buffer.getvalue()
    buffer.close()
    return payload


def prefer_ocr_fields(raw_fields, account_fields=None, account_result=None):
    raw_fields = raw_fields or {}
    account_fields = account_fields or {}
    account_result = account_result or {}
    trust_account = (
        account_result.get("matched_by") in {"student_id_exact", "student_id_near", "profile_match"}
        and bool(account_fields)
        and not account_result.get("auto_created")
    )
    merged = {}
    for key in ["department", "student_id", "grade", "name"]:
        raw_value = (raw_fields.get(key) or "").strip()
        account_value = (account_fields.get(key) or "").strip()
        if trust_account and account_value:
            merged[key] = account_value
            continue
        if raw_value:
            merged[key] = raw_value
        else:
            merged[key] = account_value or raw_value
    return merged


def ensure_default_template():
    if not DEFAULT_TEMPLATE_FILE.exists():
        return None

    preview_abs = STATIC_DIR / DEFAULT_TEMPLATE_PREVIEW_REL
    template_image, _ = load_file_as_page(str(DEFAULT_TEMPLATE_FILE))
    save_image_path(str(preview_abs), template_image)
    config = build_default_template_config(str(preview_abs))

    existing = get_template_by_name(DEFAULT_TEMPLATE_NAME)
    source_filename = DEFAULT_TEMPLATE_FILE.name
    preview_rel = DEFAULT_TEMPLATE_PREVIEW_REL.replace("\\", "/")
    config_json = json.dumps(config, ensure_ascii=False)

    if existing:
        update_template(
            existing["id"],
            DEFAULT_TEMPLATE_NAME,
            source_filename,
            preview_rel,
            config["page_size"]["width"],
            config["page_size"]["height"],
            config_json,
        )
        return get_template(existing["id"])

    template_id = create_template(
        DEFAULT_TEMPLATE_NAME,
        source_filename,
        preview_rel,
        config["page_size"]["width"],
        config["page_size"]["height"],
        config_json,
    )
    return get_template(template_id)


def current_user_row():
    return get_user_by_id(current_user.id)


def is_super_admin():
    return (
        current_user.is_authenticated
        and current_user.role == "admin"
        and (current_user.student_id or "").strip().lower() == SUPER_ADMIN_STUDENT_ID
    )


def can_access_record(record):
    if current_user.role == "admin":
        return True
    return str(record["student_user_id"] or "") == str(current_user.id) or record["student_id"] == current_user.student_id


def exam_grading_dashboard_payload(exam_id):
    views = record_views_for_export(get_records_by_exam_id(exam_id))
    summary = summarize_record_views(views)
    records = []
    for view in views:
        fields = display_fields(view)
        subjective_results = view.get("subjective_results") or {}
        subjective_questions = subjective_question_numbers([view])
        subjective_graded = sum(
            1
            for question_number in subjective_questions
            if (subjective_results.get(str(question_number)) or {}).get("status") != "ungraded"
        )
        records.append(
            {
                "record_id": view.get("id"),
                "name": fields.get("name") or "-",
                "student_id": fields.get("student_id") or "-",
                "department": fields.get("department") or "-",
                "grade": fields.get("grade") or "-",
                "objective_score": view.get("score") or 0,
                "subjective_score": view.get("objective_score") or 0,
                "total_score": view.get("total_score") or 0,
                "correct": view.get("correct") or 0,
                "wrong": view.get("wrong") or 0,
                "unanswered": view.get("unanswered") or 0,
                "subjective_status": f"{subjective_graded}/{len(subjective_questions)}" if subjective_questions else "-",
                "created_at": view.get("created_at_display") or "",
            }
        )
    return {"summary": summary, "records": records}


@app.route("/")
def index():
    if current_user.is_authenticated:
        if current_user.role == "admin":
            return redirect(url_for("dashboard"))
        return redirect(url_for("student_scores"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        account = request.form.get("account", "").strip()
        password = request.form.get("password", "").strip()
        user = get_user_by_student_id(account)

        if not user or not check_password_hash(user["password"], password):
            flash("학번 또는 비밀번호가 올바르지 않습니다.", "error")
            return render_template("login.html")

        login_user(User(user))
        if user["role"] == "admin":
            return redirect(url_for("dashboard"))
        return redirect(url_for("student_scores"))

    return render_template("login.html")


@app.route("/register", methods=["POST"])
def register():
    student_id = request.form.get("student_id", "").strip()
    password = request.form.get("password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()
    name = request.form.get("name", "").strip()
    grade = request.form.get("grade", "").strip()
    gender = request.form.get("gender", "").strip()
    email = request.form.get("email", "").strip()
    department = request.form.get("department", "").strip()

    if password != confirm_password:
        flash("비밀번호 확인이 일치하지 않습니다.", "error")
        return redirect(url_for("login"))

    if not student_id or not password or not name:
        flash("학번, 비밀번호, 이름은 필수입니다.", "error")
        return redirect(url_for("login"))

    created = create_user(
        student_id=student_id,
        password=password,
        name=name,
        grade=grade,
        gender=gender,
        email=email,
        role="user",
        department=department,
    )
    if created:
        flash("회원가입이 완료되었습니다. 로그인해 주세요.", "success")
    else:
        flash("이미 존재하는 학번입니다.", "error")
    return redirect(url_for("login"))


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/dashboard")
@login_required
def dashboard():
    if current_user.role != "admin":
        return redirect(url_for("student_scores"))

    templates = [template_view_model(row) for row in list_templates()]
    exams = [exam_view_model(row) for row in list_exams()]
    for exam_data in exams:
        exam_data["grading_status"] = exam_grading_dashboard_payload(exam_data["id"])
    edit_exam_id = request.args.get("edit_exam", type=int)
    edit_row = get_exam(edit_exam_id) if edit_exam_id else None
    edit_exam = exam_view_model(edit_row) if edit_row else None
    return render_template(
        "dashboard.html",
        user=current_user,
        templates=templates,
        exams=exams,
        edit_exam=edit_exam,
    )


@app.route("/admin/exams/save", methods=["POST"])
@login_required
@admin_required
def save_exam():
    exam_id = request.form.get("exam_id", "").strip()
    template_id = request.form.get("template_id", type=int)
    title = request.form.get("title", "").strip()
    description = request.form.get("description", "").strip()
    objective_count = request.form.get("objective_count", type=int)
    subjective_count = request.form.get("subjective_count", type=int) or 0
    option_count = request.form.get("option_count", type=int) or 5
    option_mode = request.form.get("option_mode", "numeric")
    custom_options = request.form.get("custom_options", "")
    question_count = objective_count or request.form.get("question_count", type=int)
    answer_key_text = request.form.get("answer_key", "").strip()
    active = 1 if request.form.get("active") == "on" else 0
    layout_config = layout_config_from_form()

    if not title or not question_count:
        flash("시험명과 객관식 문항 수는 필수입니다.", "error")
        return redirect(url_for("dashboard"))

    if question_count < 1 or question_count > 300:
        flash("객관식 문항 수는 1~300 사이로 설정해 주세요.", "error")
        return redirect(url_for("dashboard", edit_exam=exam_id) if exam_id else url_for("dashboard"))

    if subjective_count < 0 or subjective_count > 200:
        flash("주관식 문항 수는 0~200 사이로 설정해 주세요.", "error")
        return redirect(url_for("dashboard", edit_exam=exam_id) if exam_id else url_for("dashboard"))

    try:
        option_labels = normalize_option_labels(option_mode, option_count, custom_options)
        answer_key = parse_answer_key_input(answer_key_text, question_count, option_labels)
    except ValueError as exc:
        flash(str(exc), "error")
        if exam_id:
            return redirect(url_for("dashboard", edit_exam=exam_id))
        return redirect(url_for("dashboard"))

    generated_template = create_generated_template(title, question_count, subjective_count, option_labels, layout_config)
    template_id = generated_template["id"]

    answer_key_json = json.dumps({str(k): v for k, v in answer_key.items()}, ensure_ascii=False)
    if exam_id:
        update_exam(int(exam_id), template_id, title, description, question_count, answer_key_json, active)
        flash("시험과 OMR 양식이 수정되었습니다. 새 PDF를 바로 출력할 수 있습니다.", "success")
    else:
        create_exam(template_id, title, description, question_count, answer_key_json, active)
        flash("새 시험과 OMR 양식이 생성되었습니다. 미리보기 확인 후 PDF를 배포하세요.", "success")
    return redirect(url_for("dashboard"))


@app.route("/exam/<int:exam_id>")
@login_required
@admin_required
def exam_page(exam_id):
    exam = get_exam(exam_id)
    if not exam:
        flash("시험을 찾을 수 없습니다.", "error")
        return redirect(url_for("dashboard"))

    exam_data = exam_view_model(exam)
    template_data = template_view_model(get_template(exam["template_id"]))
    return render_template("exam.html", user=current_user, exam=exam_data, template=template_data)


@app.route("/upload/exam/<int:exam_id>", methods=["POST"])
@login_required
@admin_required
def upload_exam_file(exam_id):
    exam = get_exam(exam_id)
    if not exam:
        return jsonify({"success": False, "error": "시험 정보를 찾을 수 없습니다."}), 404

    if "file" not in request.files:
        return jsonify({"success": False, "error": "업로드할 파일이 없습니다."}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"success": False, "error": "파일명을 확인해 주세요."}), 400

    if not allowed_file(file.filename):
        return jsonify({"success": False, "error": "PDF 또는 이미지 파일만 지원합니다."}), 400

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    suffix = Path(file.filename).suffix.lower()
    source_filename = f"{timestamp}{suffix}"
    source_abs = UPLOAD_DIR / source_filename
    file.save(source_abs)
    source_hash = file_sha256(source_abs)

    template_row = get_template(exam["template_id"])
    template_config = json.loads(exam["config_json"])
    preview_abs = STATIC_DIR / template_row["preview_image"]
    answer_key = parse_answer_key_json(exam["answer_key_json"])

    try:
        result = process_submission(
            str(source_abs),
            str(preview_abs),
            template_config,
            answer_key,
            filename_hint=file.filename,
        )
    except Exception as exc:
        return jsonify({"success": False, "error": str(exc)}), 500

    original_preview_filename = f"{timestamp}_original.png"
    annotated_filename = f"{timestamp}_annotated.png"
    answer_area_filename = f"{timestamp}_answer_area.png"
    sheet_filename = f"{timestamp}_sheet.png"

    original_preview_image, _ = load_file_as_page(str(source_abs))
    save_image_path(str(UPLOAD_DIR / original_preview_filename), original_preview_image)
    save_image_path(str(RESULT_DIR / annotated_filename), result["annotated_image"])
    save_image_path(str(RESULT_DIR / answer_area_filename), result["answer_area_image"])
    save_image_path(str(RESULT_DIR / sheet_filename), result["warped_image"])

    field_images = []
    for field_name, field_image in result["field_crops"].items():
        field_filename = f"{timestamp}_{field_name}.png"
        save_image_path(str(RESULT_DIR / field_filename), field_image)
        field_images.append(
            {
                "field": field_name,
                "file": field_filename,
                "url": url_for("result_file", filename=field_filename),
            }
        )

    subjective_images = []
    for item in result.get("subjective_images", []):
        question_number = int(item["question_number"])
        subjective_filename = f"{timestamp}_subjective_q{question_number}.png"
        save_image_path(str(RESULT_DIR / subjective_filename), item["image"])
        subjective_images.append(
            {
                "question_number": question_number,
                "page_number": int(item.get("page_number") or 1),
                "region": item.get("region", []),
                "file": subjective_filename,
                "url": url_for("result_file", filename=subjective_filename),
            }
        )

    raw_recognized = result["recognized_fields"]
    account_result = upsert_student_account(
        raw_recognized.get("student_id", ""),
        raw_recognized.get("name", ""),
        raw_recognized.get("grade", ""),
        raw_recognized.get("department", ""),
    )
    student_user = account_result["user"] if account_result else None
    recognized = prefer_ocr_fields(
        raw_recognized,
        account_result["resolved_fields"] if account_result else {},
        account_result,
    )
    if student_user:
        student_user = get_user_by_id(student_user["id"])

    sheet_images = [
        {
            "title": "답안 작성 화면",
            "file": sheet_filename,
            "url": url_for("result_file", filename=sheet_filename),
        }
    ]
    ocr_payload = {
        "fields": recognized,
        "raw_fields": raw_recognized,
        "details": result["ocr_debug"],
        "field_images": field_images,
        "sheet_images": sheet_images,
        "subjective_images": subjective_images,
        "account_match": {
            "matched_by": account_result["matched_by"] if account_result else "unresolved",
            "linked_existing_user": bool(account_result and account_result["linked_existing_user"]),
            "created": bool(account_result and account_result["created"]),
            "auto_created": bool(account_result and account_result["auto_created"]),
            "meta": account_result["match_meta"] if account_result else {},
        },
    }
    record_id = save_recognition_record(
        uploader_user_id=int(current_user.id),
        exam_id=exam["id"],
        template_id=template_row["id"],
        exam_title=exam["title"],
        template_name=template_row["name"],
        student_user_id=student_user["id"] if student_user else None,
        student_name=recognized.get("name", ""),
        student_id=recognized.get("student_id", ""),
        grade=recognized.get("grade", ""),
        department=recognized.get("department", ""),
        evaluation=result["evaluation"],
        original_image=original_preview_filename,
        annotated_image=annotated_filename,
        cropped_choice_image=answer_area_filename,
        answers_json=json.dumps(result["student_answers"], ensure_ascii=False),
        ocr_json=json.dumps(ocr_payload, ensure_ascii=False),
        source_filename=source_filename,
        source_kind=result["source_kind"],
        source_hash=source_hash,
        subjective_images=subjective_images,
        subjective_results={},
    )

    auto_replaced_record_ids = []
    duplicate_candidates = []
    student_id_for_duplicate = recognized.get("student_id", "")
    exact_duplicates = get_duplicate_records_by_hash(
        exam["id"],
        student_id_for_duplicate,
        source_hash,
        exclude_record_id=record_id,
    )
    if exact_duplicates:
        auto_replaced_record_ids = [row["id"] for row in exact_duplicates]
        delete_records(auto_replaced_record_ids)
    duplicate_candidates = get_duplicate_records(
        exam["id"],
        student_id_for_duplicate,
        exclude_record_id=record_id,
    )

    current_record = get_record_by_id(record_id)
    current_view = record_view_model(current_record) if current_record else None
    answer_rows = build_answer_rows(result["student_answers"], answer_key)

    return jsonify(
        {
            "success": True,
            "record_id": record_id,
            "evaluation": result["evaluation"],
            "student_answers": result["student_answers"],
            "recognized_fields": recognized,
            "raw_recognized_fields": raw_recognized,
            "field_images": field_images,
            "sheet_images": sheet_images,
            "subjective_images": subjective_images,
            "subjective_results": {},
            "answer_rows": answer_rows,
            "annotated_image": url_for("result_file", filename=annotated_filename),
            "cropped_choice_image": url_for("result_file", filename=answer_area_filename),
            "original_image": url_for("uploaded_file", filename=original_preview_filename),
            "objective_score": current_view["objective_score"] if current_view else 0,
            "total_score": current_view["total_score"] if current_view else result["evaluation"]["percentage"],
            "account_match": ocr_payload["account_match"],
            "auto_account_created": bool(account_result and account_result["created"]),
            "auto_replaced_record_ids": auto_replaced_record_ids,
            "duplicate_conflict": bool(duplicate_candidates),
            "duplicate_candidates": [duplicate_record_payload(row) for row in duplicate_candidates],
            "current_record": duplicate_record_payload(current_record) if current_record else None,
        }
    )


@app.route("/admin/duplicates/resolve", methods=["POST"])
@login_required
@admin_required
def resolve_duplicate_records():
    payload = request.get_json(force=True)
    keep_record_id = int(payload.get("keep_record_id") or 0)
    duplicate_record_ids = [
        int(record_id)
        for record_id in payload.get("duplicate_record_ids", [])
        if str(record_id).strip()
    ]
    all_ids = sorted(set(duplicate_record_ids + [keep_record_id]))
    if not keep_record_id or len(all_ids) < 2:
        return jsonify({"success": False, "error": "중복 처리할 기록을 확인해 주세요."}), 400

    records = [get_record_by_id(record_id) for record_id in all_ids]
    records = [record for record in records if record]
    if len(records) != len(all_ids):
        return jsonify({"success": False, "error": "일부 기록을 찾을 수 없습니다."}), 404

    exam_ids = {record["exam_id"] for record in records}
    student_ids = {record["student_id"] for record in records}
    if len(exam_ids) != 1 or len(student_ids) != 1:
        return jsonify({"success": False, "error": "같은 시험과 같은 학생의 기록만 중복 처리할 수 있습니다."}), 400

    delete_ids = [record_id for record_id in all_ids if record_id != keep_record_id]
    deleted = delete_records(delete_ids)
    return jsonify({"success": True, "deleted": deleted, "kept": keep_record_id})


@app.route("/recognition-history")
@login_required
@admin_required
def recognition_history():
    search = request.args.get("search", "").strip()
    records = record_views_for_export(get_all_records_admin(search))
    return render_template("recognition_history.html", user=current_user, records=records, search=search)


@app.route("/admin/update", methods=["POST"])
@login_required
@admin_required
def admin_update_record():
    record_id = request.form.get("id", type=int)
    name = request.form.get("name", "").strip()
    student_id = request.form.get("student_id", "").strip()
    grade = request.form.get("grade", "").strip()
    department = request.form.get("department", "").strip()
    update_record_student_info(record_id, name, student_id, grade, department)
    record = get_record_by_id(record_id)
    view = record_view_model(record) if record else None
    return jsonify({"success": True, "record": view})


@app.route("/admin/delete/<int:record_id>")
@login_required
@admin_required
def admin_delete_record(record_id):
    delete_record(record_id)
    return jsonify({"success": True})


@app.route("/save-objective-score", methods=["POST"])
@login_required
@admin_required
def save_objective_score_route():
    record_id = request.form.get("record_id", type=int)
    objective_score = request.form.get("objective_score", type=float)
    success = update_objective_score(record_id, objective_score)
    return jsonify({"success": success})


@app.route("/save-subjective-grading", methods=["POST"])
@login_required
@admin_required
def save_subjective_grading_route():
    payload = request.get_json(force=True)
    record_id = int(payload.get("record_id") or 0)
    subjective_results = payload.get("subjective_results") or {}
    success = update_subjective_grading(record_id, subjective_results)
    record = record_view_model(get_record_by_id(record_id)) if success else None
    return jsonify(
        {
            "success": success,
            "objective_score": record["objective_score"] if record else 0,
            "total_score": record["total_score"] if record else 0,
            "subjective_results": record["subjective_results"] if record else {},
        }
    )


@app.route("/student/scores")
@login_required
@student_required
def student_scores():
    records = [
        record_view_model(row)
        for row in get_user_records_for_account(int(current_user.id), current_user.student_id)
    ]
    return render_template("student_scores.html", user=current_user_row(), records=records)


@app.route("/admin/stats")
@login_required
@admin_required
def admin_stats():
    stats = get_exam_statistics()
    selected_exam_id = request.args.get("exam_id", type=int)
    if selected_exam_id is None and stats:
        selected_exam_id = stats[0]["exam_id"]
    selected_exam = next((item for item in stats if item["exam_id"] == selected_exam_id), None)
    dist = get_exam_score_distribution(selected_exam_id)
    summary = get_exam_summary(selected_exam_id)
    return render_template(
        "admin_stats.html",
        user=current_user,
        stats=stats,
        dist=dist,
        summary=summary,
        selected_exam=selected_exam,
        selected_exam_id=selected_exam_id,
    )


@app.route("/admin/users")
@login_required
@admin_required
def admin_users():
    search = request.args.get("search", "").strip()
    users = [dict(row) for row in get_all_users(search)]
    return render_template(
        "admin_users.html",
        user=current_user,
        users=users,
        search=search,
        can_grant_admin=is_super_admin(),
        super_admin_student_id=SUPER_ADMIN_STUDENT_ID,
    )


@app.route("/get-user/<int:user_id>")
@login_required
@admin_required
def get_user(user_id):
    row = get_user_by_id(user_id)
    return jsonify(dict(row) if row else {})


@app.route("/admin/user/update", methods=["POST"])
@login_required
@admin_required
def admin_user_update():
    user_id = request.form.get("id", type=int)
    target_user = get_user_by_id(user_id)
    if not target_user:
        return jsonify({"success": False, "msg": "사용자를 찾을 수 없습니다."}), 404

    requested_role = request.form.get("role", "").strip() or target_user["role"]
    if requested_role != target_user["role"] and not is_super_admin():
        return jsonify({"success": False, "msg": "최고 관리자만 권한을 변경할 수 있습니다."}), 403
    if (
        int(current_user.id) == int(user_id)
        and (target_user["student_id"] or "").strip().lower() == SUPER_ADMIN_STUDENT_ID
    ):
        requested_role = "admin"

    admin_update_user(
        user_id,
        request.form.get("student_id", "").strip(),
        request.form.get("name", "").strip(),
        request.form.get("grade", "").strip(),
        request.form.get("gender", "").strip(),
        request.form.get("email", "").strip(),
        requested_role,
        request.form.get("department", "").strip(),
    )
    return jsonify({"success": True})


@app.route("/admin/user/delete/<int:user_id>")
@login_required
@admin_required
def admin_user_delete(user_id):
    if int(current_user.id) == user_id:
        return jsonify({"success": False, "msg": "본인 계정은 삭제할 수 없습니다."})
    target_user = get_user_by_id(user_id)
    if target_user and target_user["role"] == "admin" and not is_super_admin():
        return jsonify({"success": False, "msg": "최고 관리자만 관리자 계정을 삭제할 수 있습니다."}), 403
    delete_user(user_id)
    return jsonify({"success": True})


@app.route("/admin/user/reset-pwd", methods=["POST"])
@login_required
@admin_required
def admin_user_reset_pwd():
    user_id = request.form.get("user_id", type=int)
    new_password = request.form.get("new_password", "").strip()
    update_user_password(user_id, new_password)
    return jsonify({"success": True})


@app.route("/profile", methods=["GET", "POST"])
@login_required
def profile():
    user_row = current_user_row()
    if request.method == "POST":
        action = request.form.get("action")
        if action == "update_profile":
            update_user_info(
                user_row["id"],
                request.form.get("name", "").strip(),
                request.form.get("grade", "").strip(),
                request.form.get("gender", "").strip(),
                request.form.get("email", "").strip(),
                request.form.get("department", "").strip(),
            )
            flash("프로필이 수정되었습니다.", "success")
        elif action == "change_password":
            current_password = request.form.get("current_password", "").strip()
            new_password = request.form.get("new_password", "").strip()
            confirm_password = request.form.get("confirm_password", "").strip()
            if new_password != confirm_password:
                flash("새 비밀번호 확인이 일치하지 않습니다.", "error")
                return redirect(url_for("profile"))
            if not check_password_hash(user_row["password"], current_password):
                flash("현재 비밀번호가 올바르지 않습니다.", "error")
                return redirect(url_for("profile"))
            update_user_password(user_row["id"], new_password)
            flash("비밀번호가 변경되었습니다.", "success")
        return redirect(url_for("profile"))

    template_name = "profile1.html" if current_user.role == "admin" else "profile.html"
    return render_template(template_name, user=user_row)


@app.route("/profile1", methods=["GET", "POST"])
@login_required
@admin_required
def profile_admin():
    return profile()


@app.route("/uploads/<filename>")
@login_required
def uploaded_file(filename):
    return send_from_directory(app.config["UPLOAD_FOLDER"], filename)


@app.route("/results/<filename>")
@login_required
def result_file(filename):
    return send_from_directory(app.config["RESULTS_FOLDER"], filename)


@app.route("/admin/templates/<int:template_id>/pdf")
@login_required
@admin_required
def download_template_pdf(template_id):
    template = get_template(template_id)
    if not template:
        return "Template not found", 404

    source_path = (BASE_DIR / template["source_filename"]).resolve()
    base_path = BASE_DIR.resolve()
    if base_path not in source_path.parents and source_path != base_path:
        return "Invalid template path", 400
    if not source_path.exists():
        return "Template PDF not found", 404

    safe_name = "".join(ch if ch.isalnum() else "_" for ch in template["name"])[:80] or "omr_template"
    return send_file(source_path, as_attachment=True, download_name=f"{safe_name}.pdf")


@app.route("/export-pdf/<int:record_id>")
@login_required
def export_pdf(record_id):
    record = get_record_by_id(record_id)
    if not record or not can_access_record(record):
        return "Record not found", 404

    view = record_views_for_export([record])[0]
    payload = build_grading_pdf([view], scope_label=f"record_{record_id}")
    return send_file(
        BytesIO(payload),
        mimetype="application/pdf",
        as_attachment=True,
        download_name=f"record_{record_id}.pdf",
    )


@app.route("/export-single-xlsx/<int:record_id>")
@login_required
def export_single_xlsx(record_id):
    record = get_record_by_id(record_id)
    if not record or not can_access_record(record):
        return "Record not found", 404

    views = record_views_for_export([record])
    output = build_grading_workbook(views, scope_label=f"record_{record_id}")
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"record_{record_id}.xlsx",
    )


@app.route("/export-all-xlsx")
@login_required
@admin_required
def export_all_xlsx():
    rows = record_views_for_export(get_all_records_admin(""))
    output = build_grading_workbook(rows, scope_label="전체 채점 기록")
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="all_records.xlsx",
    )


@app.route("/export-exam-xlsx/<int:exam_id>")
@login_required
@admin_required
def export_exam_xlsx(exam_id):
    exam = get_exam(exam_id)
    if not exam:
        return "Exam not found", 404

    views = record_views_for_export(get_records_by_exam_id(exam_id))
    output = build_grading_workbook(views, exam=exam, scope_label=exam["title"])
    filename = f"exam_{exam_id}_{safe_filename_part(exam['title'])}_grading.xlsx"
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/export-exam-pdf/<int:exam_id>")
@login_required
@admin_required
def export_exam_pdf(exam_id):
    exam = get_exam(exam_id)
    if not exam:
        return "Exam not found", 404

    views = record_views_for_export(get_records_by_exam_id(exam_id))
    payload = build_grading_pdf(views, exam=exam, scope_label=exam["title"])
    filename = f"exam_{exam_id}_{safe_filename_part(exam['title'])}_grading.pdf"
    return send_file(
        BytesIO(payload),
        mimetype="application/pdf",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/admin/exams/<int:exam_id>/import-grading", methods=["POST"])
@login_required
@admin_required
def import_exam_grading(exam_id):
    exam = get_exam(exam_id)
    if not exam:
        flash("시험을 찾을 수 없습니다.", "error")
        return redirect(url_for("dashboard"))

    upload = request.files.get("grading_file")
    if not upload or not upload.filename:
        flash("업로드할 엑셀 파일을 선택해 주세요.", "error")
        return redirect(request.referrer or url_for("dashboard"))
    if not upload.filename.lower().endswith(".xlsx"):
        flash("수정 반영은 .xlsx 파일만 지원합니다.", "error")
        return redirect(request.referrer or url_for("dashboard"))

    try:
        sheets = pd.read_excel(upload, sheet_name=None, dtype=object)
    except Exception as exc:
        flash(f"엑셀 파일을 읽을 수 없습니다: {exc}", "error")
        return redirect(request.referrer or url_for("dashboard"))

    records_by_id = {int(row["id"]): row for row in get_records_by_exam_id(exam_id)}
    answer_key = parse_answer_key_json(exam["answer_key_json"])
    updated_info = 0
    updated_objective = 0
    updated_subjective = 0
    skipped = 0

    records_sheet = sheets.get("Records")
    subjective_total_updates = {}
    if records_sheet is not None:
        for _, raw_row in records_sheet.iterrows():
            record_id = int_cell(first_row_value(raw_row, "Record ID", "record_id", "기록 ID"))
            if not record_id or record_id not in records_by_id:
                if record_id:
                    skipped += 1
                continue

            record = records_by_id[record_id]
            current_view = record_view_model(record)
            current_fields = display_fields(current_view)
            corrected_name = first_row_value(raw_row, "수정사항", "수정 이름", "Corrected Name")
            corrected_student_id = first_row_value(raw_row, "수정사항.1", "수정 학번", "Corrected Student ID")
            corrected_department = first_row_value(raw_row, "수정사항.2", "수정 학과", "Corrected Department")
            corrected_grade = first_row_value(raw_row, "수정사항.3", "수정 학년", "Corrected Grade")
            name = text_cell(corrected_name) or current_fields["name"]
            student_id = text_cell(corrected_student_id) or current_fields["student_id"]
            department = text_cell(corrected_department) or current_fields["department"]
            grade = text_cell(corrected_grade) or current_fields["grade"]
            has_info_update = any(
                not is_blank_cell(value)
                for value in [corrected_name, corrected_student_id, corrected_department, corrected_grade]
            )
            if has_info_update:
                account_result = upsert_student_account(student_id, name, grade, department) if student_id else None
                student_user = account_result["user"] if account_result else None
                update_record_student_info(
                    record_id,
                    name,
                    student_id,
                    grade,
                    department,
                    student_user["id"] if student_user else None,
                )
                records_by_id[record_id] = get_record_by_id(record_id)
                updated_info += 1

            subjective_total = float_cell(
                first_row_value(raw_row, "수정사항.4", "수정 주관식 총점", "Corrected Subjective Total")
            )
            if subjective_total is not None:
                subjective_total_updates[record_id] = max(0.0, subjective_total)

    objective_sheet = sheets.get("Objective Grading")
    objective_updates = {}
    if objective_sheet is not None:
        for _, raw_row in objective_sheet.iterrows():
            record_id = int_cell(first_row_value(raw_row, "Record ID", "record_id", "기록 ID"))
            question_number = int_cell(first_row_value(raw_row, "문항", "Question"))
            if not record_id or record_id not in records_by_id or not question_number:
                if record_id:
                    skipped += 1
                continue
            corrected_answer = text_cell(first_row_value(raw_row, "수정 답안", "Corrected Answer"))
            manual_status_raw = first_row_value(raw_row, "수동 상태", "Manual Status")
            if not corrected_answer and is_blank_cell(manual_status_raw):
                continue
            objective_updates.setdefault(record_id, {})[question_number] = {
                "corrected_answer": corrected_answer,
                "manual_status": normalize_grading_status(manual_status_raw, default=""),
            }

    for record_id, updates in objective_updates.items():
        record = records_by_id[record_id]
        answers = parse_json_field(record, "answers_json", {})
        for question_number, change in updates.items():
            key = str(question_number)
            status = change.get("manual_status")
            corrected_answer = change.get("corrected_answer")
            if corrected_answer:
                answers[key] = corrected_answer
            elif status == "correct":
                answers[key] = answer_key.get(question_number, "")
            elif status == "wrong":
                current_answer = answers.get(key)
                correct_answer = answer_key.get(question_number, "")
                if current_answer in {"", None} or str(current_answer) == str(correct_answer):
                    answers[key] = "__MANUAL_WRONG__"
            elif status == "unanswered":
                answers[key] = None
        if update_record_objective_answers(record_id, answers, answer_key):
            records_by_id[record_id] = get_record_by_id(record_id)
            updated_objective += 1

    subjective_sheet = sheets.get("Subjective Grading")
    subjective_updates = {}
    if subjective_sheet is not None:
        for _, raw_row in subjective_sheet.iterrows():
            record_id = int_cell(first_row_value(raw_row, "Record ID", "record_id", "기록 ID"))
            question_number = int_cell(first_row_value(raw_row, "문항", "Question"))
            if not record_id or record_id not in records_by_id or not question_number:
                if record_id:
                    skipped += 1
                continue
            new_score = float_cell(first_row_value(raw_row, "수정 점수", "New Score"))
            new_status_raw = first_row_value(raw_row, "수정 상태", "New Status")
            comment = text_cell(first_row_value(raw_row, "코멘트", "Comment"))
            if new_score is None and is_blank_cell(new_status_raw) and not comment:
                continue
            subjective_updates.setdefault(record_id, {})[str(question_number)] = {
                "score": new_score,
                "status": normalize_grading_status(new_status_raw, default=""),
                "comment": comment,
            }

    for record_id, total_score in subjective_total_updates.items():
        if record_id not in subjective_updates and update_objective_score(record_id, total_score):
            records_by_id[record_id] = get_record_by_id(record_id)
            updated_subjective += 1

    for record_id, updates in subjective_updates.items():
        current = parse_json_field(records_by_id[record_id], "sa_result", {})
        for question_key, change in updates.items():
            item = current.get(question_key) or {"status": "ungraded", "score": 0, "comment": ""}
            score = item.get("score", 0) if change["score"] is None else max(0.0, change["score"])
            status = change["status"] or item.get("status") or ("correct" if score > 0 else "wrong")
            current[question_key] = {
                "status": status,
                "score": score,
                "comment": change["comment"] if change["comment"] else item.get("comment", ""),
            }
        if update_subjective_grading(record_id, current):
            records_by_id[record_id] = get_record_by_id(record_id)
            updated_subjective += 1

    flash(
        f"엑셀 반영 완료: 인적사항 {updated_info}건, 객관식 {updated_objective}명, 주관식 {updated_subjective}명"
        + (f", 건너뜀 {skipped}건" if skipped else ""),
        "success",
    )
    return redirect(request.referrer or url_for("exam_page", exam_id=exam_id))


@app.route("/export-batch-results", methods=["POST"])
@login_required
@admin_required
def export_batch_results():
    payload = request.get_json(force=True)
    raw_results = payload.get("raw_results", [])
    record_ids = [
        int(item.get("record_id"))
        for item in raw_results
        if str(item.get("record_id") or "").isdigit()
    ]
    if record_ids:
        rows = [get_record_by_id(record_id) for record_id in record_ids]
        rows = [row for row in rows if row]
        views = record_views_for_export(rows)
        output = build_grading_workbook(views, scope_label=payload.get("exam_title", "현재 배치"))
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="batch_results.xlsx",
        )

    summary_rows = []
    answer_rows = []
    for index, item in enumerate(raw_results, start=1):
        fields = item.get("recognized_fields", {})
        evaluation = item.get("evaluation", {})
        summary_rows.append(
            {
                "No": index,
                "File Name": item.get("fileName"),
                "Exam": payload.get("exam_title", ""),
                "Name": fields.get("name", ""),
                "Student ID": fields.get("student_id", ""),
                "Department": fields.get("department", ""),
                "Grade": fields.get("grade", ""),
                "Total Questions": evaluation.get("total", 0),
                "Correct": evaluation.get("correct", 0),
                "Wrong": evaluation.get("wrong", 0),
                "Unanswered": evaluation.get("unanswered", 0),
                "Score (%)": evaluation.get("percentage", 0),
                "Manual Score": item.get("objective_score", 0),
                "Total Score": item.get("total_score", evaluation.get("percentage", 0)),
            }
        )
        answer_details = item.get("answer_rows") or []
        if answer_details:
            for answer_detail in answer_details:
                answer_rows.append(
                    {
                        "File Name": item.get("fileName"),
                        "Student ID": fields.get("student_id", ""),
                        "Question": int(answer_detail.get("question_number", 0)),
                        "Answer": answer_detail.get("student_answer"),
                        "Correct Answer": answer_detail.get("correct_answer"),
                        "Status": answer_detail.get("status"),
                    }
                )
            continue

        for question_number, answer in sorted(item.get("student_answers", {}).items(), key=lambda row: int(row[0])):
            answer_rows.append(
                {
                    "File Name": item.get("fileName"),
                    "Student ID": fields.get("student_id", ""),
                    "Question": int(question_number),
                    "Answer": answer,
                }
            )

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
        pd.DataFrame(answer_rows).to_excel(writer, sheet_name="Answers", index=False)

    output.seek(0)
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="batch_results.xlsx",
    )


with app.app_context():
    init_db()
    ensure_default_template()


if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5003)
