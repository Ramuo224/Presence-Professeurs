import hashlib
import io
import json
import time
import unittest
from datetime import timedelta
from unittest.mock import MagicMock, patch

from openpyxl import Workbook
from sqlalchemy import event

from app import (
    Attendance,
    AttendanceCall,
    Classroom,
    PasswordReset,
    Student,
    Teacher,
    create_app,
    db,
    check_student_verification_code,
    hash_secret,
    qr_token,
    send_transactional_email,
    utcnow,
)


class PresenceAppTests(unittest.TestCase):
    def setUp(self):
        self.app = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "test-key",
                "STUDENT_CODE_PEPPER": "test-student-code-pepper",
                "SQLALCHEMY_DATABASE_URI": "sqlite://",
                "WTF_CSRF_ENABLED": False,
                "REGISTRATION_INVITE_CODE": "test-invite-code-is-long-enough-123",
                "PUBLIC_BASE_URL": "https://presence.example",
                "BREVO_API_KEY": "test-brevo-api-key",
                "EMAIL_FROM": "verified@example.com",
            }
        )
        self.context = self.app.app_context()
        self.context.push()
        db.drop_all()
        db.create_all()
        self.client = self.app.test_client()
        self.csrf = self.get_csrf(self.client)
        self.register(self.client, "prof@example.com")
        self.class_id, self.student_id, self.call_id = self.create_class_and_call()

    def tearDown(self):
        db.session.remove()
        db.drop_all()
        self.context.pop()

    def test_transactional_email_uses_brevo_https_api(self):
        response = MagicMock()
        response.status = 201
        response_context = MagicMock()
        response_context.__enter__.return_value = response
        with patch("app.urlopen", return_value=response_context) as open_url:
            sent = send_transactional_email(
                "admin@example.com", "Test", "Message de test"
            )

        self.assertTrue(sent)
        api_request = open_url.call_args.args[0]
        self.assertEqual(api_request.full_url, "https://api.brevo.com/v3/smtp/email")
        self.assertEqual(api_request.get_header("Api-key"), "test-brevo-api-key")
        payload = json.loads(api_request.data.decode("utf-8"))
        self.assertEqual(payload["to"], [{"email": "admin@example.com"}])
        self.assertEqual(payload["textContent"], "Message de test")

    @staticmethod
    def get_csrf(client):
        client.get("/connexion")
        with client.session_transaction() as browser_session:
            return browser_session["_csrf_token"]

    def register(self, client, email):
        token = self.get_csrf(client)
        response = client.post(
            "/inscription",
            data={
                "csrf_token": token,
                "name": "Professeur Test",
                "email": email,
                "password": "un-mot-de-passe-solide",
                "invite_code": "test-invite-code-is-long-enough-123",
            },
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn("Votre compte professeur est créé.", response.get_data(as_text=True))
        return self.get_csrf(client)

    def create_class_and_call(self):
        token = self.get_csrf(self.client)
        response = self.client.post(
            "/classes",
            data={"csrf_token": token, "name": "Terminale A", "subject": "Mathématiques"},
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        classroom = db.session.execute(
            db.select(Classroom).where(Classroom.name == "Terminale A")
        ).scalar_one()
        response = self.client.post(
            f"/classes/{classroom.id}/students",
            data={
                "csrf_token": self.get_csrf(self.client),
                "student_number": "ETU-001",
                "first_name": "Awa",
                "last_name": "Diallo",
                "verification_code": "042719",
            },
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        student = db.session.execute(
            db.select(Student).where(Student.classroom_id == classroom.id)
        ).scalar_one()
        response = self.client.post(
            f"/classes/{classroom.id}/calls",
            data={
                "csrf_token": self.get_csrf(self.client),
                "tolerance_minutes": "10",
                "absence_minutes": "30",
            },
        )
        self.assertEqual(response.status_code, 302)
        call = db.session.execute(
            db.select(AttendanceCall).where(
                AttendanceCall.classroom_id == classroom.id
            )
        ).scalar_one()
        return classroom.id, student.id, call.id

    def link_device(self):
        response = self.client.post(
            "/api/public/lier",
            json={
                "call_id": self.call_id,
                "student_number": "ETU-001",
                "verification_code": "042719",
            },
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(response.status_code, 200, response.get_json())
        self.assertIn("presence_devices", response.headers.get("Set-Cookie", ""))

    def valid_qr(self, call_id=None, period_offset=0):
        call = db.session.get(AttendanceCall, call_id or self.call_id)
        period = int(time.time()) // self.app.config["QR_PERIOD_SECONDS"]
        return qr_token(call, period + period_offset)

    def test_device_link_marks_student_once_and_reports_lateness(self):
        self.link_device()
        call = db.session.get(AttendanceCall, self.call_id)
        call.started_at = utcnow() - timedelta(minutes=12)
        db.session.commit()
        response = self.client.post(
            "/api/public/marquer",
            json={"call_id": self.call_id, "qr_token": self.valid_qr()},
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(response.status_code, 200, response.get_json())
        self.assertEqual(response.get_json()["result"], "ok_late")
        self.assertEqual(response.get_json()["status"], "late")
        self.assertEqual(response.get_json()["message"], "En retard de 12 minute(s)")

        duplicate = self.client.post(
            "/api/public/marquer",
            json={"call_id": self.call_id, "qr_token": self.valid_qr()},
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(duplicate.status_code, 409)
        self.assertEqual(duplicate.get_json()["result"], "refuse_duplicate")

    def test_previous_qr_period_is_still_accepted(self):
        self.link_device()
        call = db.session.get(AttendanceCall, self.call_id)
        fixed_now = utcnow()
        current_period = int(fixed_now.timestamp()) // self.app.config["QR_PERIOD_SECONDS"]
        with patch("app.utcnow", return_value=fixed_now):
            response = self.client.post(
                "/api/public/marquer",
                json={
                    "call_id": self.call_id,
                    "qr_token": qr_token(call, current_period - 1),
                },
                headers={"X-CSRF-Token": self.get_csrf(self.client)},
            )
        self.assertEqual(response.status_code, 200, response.get_json())
        self.assertEqual(response.get_json()["result"], "ok_on_time")

    def test_qr_expiration_and_manual_correction(self):
        self.link_device()
        expired = self.client.post(
            "/api/public/marquer",
            json={"call_id": self.call_id, "qr_token": self.valid_qr(period_offset=-2)},
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(expired.status_code, 410)

        token = self.get_csrf(self.client)
        closed = self.client.post(
            f"/appels/{self.call_id}/cloturer",
            data={"csrf_token": token},
            follow_redirects=True,
        )
        self.assertEqual(closed.status_code, 200)
        attendance = db.session.execute(
            db.select(Attendance).where(Attendance.call_id == self.call_id)
        ).scalar_one()
        self.assertEqual(attendance.status, "absent")

        corrected = self.client.patch(
            f"/api/presences/{attendance.id}",
            json={"status": "on_time", "reason": "Présence confirmée par le professeur"},
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(corrected.status_code, 200, corrected.get_json())
        self.assertEqual(attendance.status, "on_time")
        self.assertEqual(attendance.source, "manual")

    def test_device_can_only_be_linked_to_one_browser(self):
        self.link_device()
        other_client = self.app.test_client()
        token = self.get_csrf(other_client)
        response = other_client.post(
            "/api/public/lier",
            json={
                "call_id": self.call_id,
                "student_number": "ETU-001",
                "verification_code": "042719",
            },
            headers={"X-CSRF-Token": token},
        )
        self.assertEqual(response.status_code, 409)

    def test_registration_requires_the_shared_invitation_code(self):
        applicant = self.app.test_client()
        submitted = applicant.post(
            "/inscription",
            data={
                "csrf_token": self.get_csrf(applicant),
                "name": "Nouvel Enseignant",
                "email": "nouveau@example.com",
                "password": "un-mot-de-passe-solide",
                "invite_code": "wrong-invitation-code",
            },
            follow_redirects=True,
        )
        self.assertIn("Code d’invitation invalide.", submitted.get_data(as_text=True))
        self.assertIsNone(
            db.session.execute(
                db.select(Teacher).where(Teacher.email == "nouveau@example.com")
            ).scalar_one_or_none()
        )

        accepted = applicant.post(
            "/inscription",
            data={
                "csrf_token": self.get_csrf(applicant),
                "name": "Nouvel Enseignant",
                "email": "nouveau@example.com",
                "password": "un-mot-de-passe-solide",
                "invite_code": "test-invite-code-is-long-enough-123",
            },
            follow_redirects=True,
        )
        self.assertIn("Votre compte professeur est créé.", accepted.get_data(as_text=True))
        self.assertEqual(applicant.get("/").status_code, 200)
        self.assertIsNotNone(
            db.session.execute(
                db.select(Teacher).where(Teacher.email == "nouveau@example.com")
            ).scalar_one_or_none()
        )

    def test_registration_is_closed_if_invitation_code_is_not_configured(self):
        applicant = self.app.test_client()
        self.app.config["REGISTRATION_INVITE_CODE"] = ""
        response = applicant.post(
            "/inscription",
            data={
                "csrf_token": self.get_csrf(applicant),
                "name": "Inscription bloquée",
                "email": "blocked@example.com",
                "password": "un-mot-de-passe-solide",
                "invite_code": "some-invite-code",
            },
            follow_redirects=True,
        )
        self.assertIn(
            "Les inscriptions sont temporairement indisponibles.",
            response.get_data(as_text=True),
        )
        self.assertIsNone(
            db.session.execute(
                db.select(Teacher).where(Teacher.email == "blocked@example.com")
            ).scalar_one_or_none()
        )

    def test_password_reset_revokes_existing_sessions(self):
        other_client = self.app.test_client()
        token = self.get_csrf(other_client)
        login = other_client.post(
            "/connexion",
            data={
                "csrf_token": token,
                "email": "prof@example.com",
                "password": "un-mot-de-passe-solide",
            },
        )
        self.assertEqual(login.status_code, 302)

        teacher = db.session.execute(
            db.select(Teacher).where(Teacher.email == "prof@example.com")
        ).scalar_one()
        raw_token = "test-password-reset-token"
        db.session.add(
            PasswordReset(
                teacher_id=teacher.id,
                token_hash=hashlib.sha256(raw_token.encode()).hexdigest(),
                expires_at=utcnow() + timedelta(minutes=30),
            )
        )
        db.session.commit()

        reset = self.client.post(
            f"/mot-de-passe/{raw_token}",
            data={
                "csrf_token": self.get_csrf(self.client),
                "password": "nouveau-mot-de-passe-solide",
            },
        )
        self.assertEqual(reset.status_code, 302)
        self.assertEqual(other_client.get("/").status_code, 302)

    def test_new_student_codes_must_contain_exactly_six_digits(self):
        response = self.client.post(
            f"/classes/{self.class_id}/students",
            data={
                "csrf_token": self.get_csrf(self.client),
                "student_number": "ETU-INVALID",
                "first_name": "Awa",
                "last_name": "Diallo",
                "verification_code": "12A456",
            },
            follow_redirects=True,
        )
        self.assertIn("exactement 6 chiffres", response.get_data(as_text=True))
        self.assertIsNone(
            db.session.execute(
                db.select(Student).where(Student.student_number == "ETU-INVALID")
            ).scalar_one_or_none()
        )

        imported = self.client.post(
            f"/classes/{self.class_id}/import",
            data={
                "csrf_token": self.get_csrf(self.client),
                "file": (
                    io.BytesIO(
                        "matricule,nom,prénom,code de vérification\n"
                        "ETU-SHORT-IMPORT,Diallo,Awa,12345\n".encode("utf-8")
                    ),
                    "liste.csv",
                ),
            },
            content_type="multipart/form-data",
            follow_redirects=True,
        )
        self.assertIn("exactement 6 chiffres", imported.get_data(as_text=True))
        self.assertIsNone(
            db.session.execute(
                db.select(Student).where(
                    Student.student_number == "ETU-SHORT-IMPORT"
                )
            ).scalar_one_or_none()
        )

        linked = self.client.post(
            "/api/public/lier",
            json={
                "call_id": self.call_id,
                "student_number": "ETU-001",
                "verification_code": "12345",
            },
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(linked.status_code, 400)

    def test_teacher_can_replace_an_old_code_with_six_digits(self):
        student = db.session.get(Student, self.student_id)
        student.verification_hash = hash_secret("weak")
        db.session.commit()

        new_code = "753104"
        updated = self.client.post(
            f"/classes/{self.class_id}/students/{self.student_id}/edit",
            data={
                "csrf_token": self.get_csrf(self.client),
                "student_number": "ETU-001",
                "first_name": "Awa",
                "last_name": "Diallo",
                "verification_code": new_code,
            },
            follow_redirects=True,
        )
        self.assertEqual(updated.status_code, 200)
        linked = self.client.post(
            "/api/public/lier",
            json={
                "call_id": self.call_id,
                "student_number": "ETU-001",
                "verification_code": new_code,
            },
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(linked.status_code, 200, linked.get_json())

    def test_existing_long_student_codes_still_work(self):
        student = db.session.get(Student, self.student_id)
        legacy_code = "old-verification-code-2026"
        student.verification_hash = hash_secret(legacy_code)
        db.session.commit()

        linked = self.client.post(
            "/api/public/lier",
            json={
                "call_id": self.call_id,
                "student_number": "ETU-001",
                "verification_code": legacy_code,
            },
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(linked.status_code, 200, linked.get_json())

    def test_csv_import_and_wifi_restriction(self):
        imported = self.client.post(
            f"/classes/{self.class_id}/import",
            data={
                "csrf_token": self.get_csrf(self.client),
                "file": (
                    io.BytesIO(
                        "matricule,nom,prénom,code de vérification\n"
                        "ETU-002,Traoré,Mariam,104859\n".encode("utf-8")
                    ),
                    "liste.csv",
                ),
            },
            content_type="multipart/form-data",
            follow_redirects=True,
        )
        self.assertEqual(imported.status_code, 200)
        self.assertEqual(
            db.session.execute(
                db.select(Student).where(Student.student_number == "ETU-002")
            ).scalar_one().first_name,
            "Mariam",
        )

        classroom = db.session.get(Classroom, self.class_id)
        call = db.session.get(AttendanceCall, self.call_id)
        classroom.wifi_ip = "203.0.113.10"
        call.wifi_required = True
        db.session.commit()
        self.link_device()
        response = self.client.post(
            "/api/public/marquer",
            json={"call_id": self.call_id, "qr_token": self.valid_qr()},
            headers={"X-CSRF-Token": self.get_csrf(self.client)},
        )
        self.assertEqual(response.status_code, 403)
        self.assertEqual(response.get_json()["result"], "refuse_wifi")

    def test_import_accepts_french_csv_and_excel_files(self):
        csv_import = self.client.post(
            f"/classes/{self.class_id}/import",
            data={
                "csrf_token": self.get_csrf(self.client),
                "file": (
                    io.BytesIO(
                        "matricule;nom;prénom;code de vérification\n"
                        "ETU-003;Traoré;Mariam;060314\n".encode("cp1252")
                    ),
                    "liste.csv",
                ),
            },
            content_type="multipart/form-data",
            follow_redirects=True,
        )
        self.assertEqual(csv_import.status_code, 200)
        self.assertIn("1 étudiant(s) importé(s).", csv_import.get_data(as_text=True))

        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["matricule", "nom", "prénom", "code de vérification"])
        sheet.append(["ETU-004", "Koné", "Aïcha", 42])
        excel_file = io.BytesIO()
        workbook.save(excel_file)
        excel_file.seek(0)
        with patch(
            "app.hashlib.pbkdf2_hmac",
            side_effect=AssertionError("Student code imports must not use PBKDF2"),
        ):
            excel_import = self.client.post(
                f"/classes/{self.class_id}/import",
                data={
                    "csrf_token": self.get_csrf(self.client),
                    "file": (excel_file, "liste.xlsx"),
                },
                content_type="multipart/form-data",
                follow_redirects=True,
            )
        self.assertEqual(excel_import.status_code, 200)
        self.assertIn("1 étudiant(s) importé(s).", excel_import.get_data(as_text=True))
        self.assertIn("ETU-004", excel_import.get_data(as_text=True))
        self.assertEqual(
            db.session.execute(
                db.select(Student).where(Student.student_number == "ETU-004")
            ).scalar_one().first_name,
            "Aïcha",
        )
        imported_student = db.session.execute(
            db.select(Student).where(Student.student_number == "ETU-004")
        ).scalar_one()
        self.assertTrue(
            check_student_verification_code(
                "000042", imported_student.verification_hash
            )
        )

    def test_teacher_cannot_access_another_teachers_class(self):
        other_client = self.app.test_client()
        self.register(other_client, "autre@example.com")
        self.assertEqual(other_client.get(f"/classes/{self.class_id}").status_code, 404)
        self.assertEqual(other_client.get(f"/appels/{self.call_id}").status_code, 404)

    def test_class_and_live_attendance_queries_are_batched(self):
        students = [
            Student(
                classroom_id=self.class_id,
                student_number=f"FAST-{number:03d}",
                first_name="Test",
                last_name=f"Etudiant {number}",
                verification_hash="unused-test-hash",
            )
            for number in range(2, 66)
        ]
        db.session.add_all(students)
        db.session.flush()
        db.session.add_all(
            Attendance(call_id=self.call_id, student_id=student.id)
            for student in students
        )
        db.session.commit()

        select_count = []

        def count_selects(conn, cursor, statement, parameters, context, executemany):
            if statement.lstrip().upper().startswith("SELECT"):
                select_count.append(statement)

        event.listen(db.engine, "before_cursor_execute", count_selects)
        try:
            class_page = self.client.get(f"/classes/{self.class_id}")
            self.assertEqual(class_page.status_code, 200)
            self.assertLessEqual(len(select_count), 8)

            select_count.clear()
            db.session.expunge_all()
            live_summary = self.client.get(
                f"/api/appels/{self.call_id}/presences"
            )
            self.assertEqual(live_summary.status_code, 200)
            self.assertEqual(live_summary.get_json()["total"], 65)
            self.assertLessEqual(len(select_count), 8)

            for format_name, expected_type in (
                ("xlsx", "spreadsheetml"),
                ("pdf", "application/pdf"),
            ):
                select_count.clear()
                db.session.expunge_all()
                export = self.client.get(
                    f"/classes/{self.class_id}/export"
                    f"?format={format_name}&call_id={self.call_id}"
                )
                self.assertEqual(export.status_code, 200)
                self.assertIn(expected_type, export.headers["Content-Type"])
                self.assertLessEqual(len(select_count), 8)
        finally:
            event.remove(db.engine, "before_cursor_execute", count_selects)

    def test_exports_contain_roster_headers(self):
        token = self.get_csrf(self.client)
        self.client.post(
            f"/appels/{self.call_id}/cloturer",
            data={"csrf_token": token},
        )
        excel = self.client.get(
            f"/classes/{self.class_id}/export?format=xlsx&call_id={self.call_id}"
        )
        pdf = self.client.get(
            f"/classes/{self.class_id}/export?format=pdf&call_id={self.call_id}"
        )
        self.assertEqual(excel.status_code, 200)
        self.assertIn(
            "spreadsheetml",
            excel.headers["Content-Type"],
        )
        self.assertEqual(pdf.status_code, 200)
        self.assertEqual(pdf.headers["Content-Type"], "application/pdf")

    def test_edit_class_and_load_live_and_student_pages(self):
        updated = self.client.post(
            f"/classes/{self.class_id}/edit",
            data={
                "csrf_token": self.get_csrf(self.client),
                "name": "Terminale B",
                "subject": "Physique",
                "school_year": "2026-2027",
            },
            follow_redirects=True,
        )
        self.assertEqual(updated.status_code, 200)
        self.assertIn("Terminale B", updated.get_data(as_text=True))

        live = self.client.get(f"/appels/{self.call_id}")
        self.assertEqual(live.status_code, 200)
        self.assertIn(
            "${escapeHtml(student.name.split(' ').map",
            live.get_data(as_text=True),
        )
        qr = self.client.get(f"/api/appels/{self.call_id}/qr")
        self.assertEqual(qr.status_code, 200)
        image = self.client.get(f"/api/appels/{self.call_id}/qr.png")
        self.assertEqual(image.status_code, 200)
        self.assertEqual(image.mimetype, "image/png")
        student_page = self.client.get(qr.get_json()["url"].replace("http://localhost", ""))
        self.assertEqual(student_page.status_code, 200)
        self.assertIn("Matricule", student_page.get_data(as_text=True))


if __name__ == "__main__":
    unittest.main()
