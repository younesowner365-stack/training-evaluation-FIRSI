
import os
import tempfile
from pathlib import Path

TEST_DB_DIR = tempfile.TemporaryDirectory(prefix="firsi_v84_")
TEST_DB_PATH = Path(TEST_DB_DIR.name) / "test_firsi.db"
os.environ['DATABASE_URL'] = "sqlite:///" + TEST_DB_PATH.as_posix()
os.environ['ENVIRONMENT']='test'
import secrets
TEST_ADMIN_PASSWORD = secrets.token_urlsafe(24)
os.environ['ADMIN_USERNAME'] = 'admin'
os.environ['ADMIN_PASSWORD'] = TEST_ADMIN_PASSWORD
from fastapi.testclient import TestClient
import main
client=TestClient(main.app)

def test_home():
    r=client.get('/')
    assert r.status_code==200
    assert 'FIRSI' in r.text

def test_defaults():
    db=main.SessionLocal()
    names={c.nom for c in db.query(main.Categorie).all()}
    assert {'Formation','Team Building','Ftour Ramadan'}.issubset(names)
    assert db.query(main.Questionnaire).count()>=3
    assert db.query(main.Question).count()>=15
    db.close()

def test_login():
    r=client.post('/auth/staff',data={'username':'admin','password':TEST_ADMIN_PASSWORD},follow_redirects=False)
    assert r.status_code==303


def test_product_owner_features():
    src=open("main.py",encoding="utf-8").read()
    assert 'a_quitte=Column(Boolean,default=False,nullable=False)' in src
    assert 'Certifiante;Diplômante;Qualifiante' in src
    assert '@app.post("/collaborateurs/{cid}/departure")' in src
    assert 'recommendationReasonBlock' in open("app/templates/evaluation_form.html",encoding="utf-8").read()
    assert 'Nombre de formations' in open("app/templates/dashboard.html",encoding="utf-8").read()


def test_exports_and_question_types():
    r=client.post('/auth/staff',data={'username':'admin','password':TEST_ADMIN_PASSWORD},follow_redirects=False)
    assert r.status_code==303
    r=client.get('/export/evaluations.xlsx',follow_redirects=False)
    assert r.status_code==200
    assert r.headers['content-type'].startswith('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    r=client.get('/export/rapport.pdf',follow_redirects=False)
    assert r.status_code==200
    assert r.headers['content-type'].startswith('application/pdf')
    html=open('app/templates/questionnaire_builder.html',encoding='utf-8').read()
    assert 'choix_multiple' in html
    eval_html=open('app/templates/evaluation_form.html',encoding='utf-8').read()
    assert "type_reponse=='choix_multiple'" in eval_html

def test_consultation_access_and_lifecycle():
    import re
    from uuid import uuid4
    guest=TestClient(main.app)
    assert guest.get('/consultations').status_code == 403
    assert guest.get('/mon-espace/consultations').status_code == 403
    staff=TestClient(main.app)
    staff.post('/auth/staff',data={'username':'admin','password':TEST_ADMIN_PASSWORD})
    page=staff.get('/consultations')
    assert page.status_code == 200
    token=re.search(r'name="csrf_token" value="([^"]+)"',page.text).group(1)
    assert staff.post('/consultations',data={'titre':'Non autorisé','csrf_token':'bad'}).status_code==403
    name='Consultation '+uuid4().hex[:8]
    r=staff.post('/consultations',data={'titre':name,'csrf_token':token},follow_redirects=False)
    assert r.status_code==303
    url=r.headers['location']; cid=int(url.split('/')[-1])
    detail=staff.get(url)
    assert detail.status_code==200
    r=staff.post(url+'/formations',data={'titre':'Power BI','dates_previsionnelles':'23-25 décembre','csrf_token':token},follow_redirects=False)
    assert r.status_code==303
    r=staff.post(url+'/statut',data={'statut':'ouverte','csrf_token':token},follow_redirects=False)
    assert r.status_code==303
    assert staff.get(url+'/export.xlsx').status_code==200
    with main.SessionLocal() as db:
        c=db.get(main.Consultation,cid)
        assert c.statut=='ouverte' and len(c.formations)==1

def test_consultation_response_lock_and_admin_unlock():
    from uuid import uuid4
    import re
    unique=uuid4().hex[:12]
    with main.SessionLocal() as db:
        admin=db.query(main.User).filter_by(username='admin').first()
        admin.must_change_password=False
        collaborator=main.Collaborateur(code='TEST-'+unique,nom='Test',prenom='Consultation',email=unique+'@example.test',password_hash=main.hash_password('TestPass!123'),must_change_password=False,actif=True)
        db.add(collaborator)
        consultation=main.Consultation(titre='Verrouillage '+unique,statut='ouverte')
        db.add(consultation);db.flush()
        formation=main.ConsultationFormation(consultation_id=consultation.id,titre='Power BI')
        db.add(formation);db.commit()
        fid=formation.id;cid=consultation.id;collab_id=collaborator.id
    collaborator_client=TestClient(main.app)
    assert collaborator_client.post('/auth/collaborateur',data={'email':unique+'@example.test','password':'TestPass!123'},follow_redirects=False).status_code==303
    page=collaborator_client.get('/mon-espace/consultations')
    token=re.search(r'name="csrf_token" value="([^"]+)"',page.text).group(1)
    endpoint=f'/mon-espace/consultations/{fid}/repondre'
    assert collaborator_client.post(endpoint,data={'choix':'oui','csrf_token':token},follow_redirects=False).status_code==303
    assert 'verrouillée' in collaborator_client.get('/mon-espace/consultations').text
    assert collaborator_client.post(endpoint,data={'choix':'non','csrf_token':token},follow_redirects=False).status_code==409
    with main.SessionLocal() as db:
        r=db.query(main.ConsultationReponse).filter_by(formation_id=fid,collaborateur_id=collab_id).one()
        assert r.choix=='oui' and not r.modification_autorisee
        rid=r.id
    staff=TestClient(main.app)
    staff.post('/auth/staff',data={'username':'admin','password':TEST_ADMIN_PASSWORD})
    detail=staff.get(f'/consultations/{cid}')
    staff_token=re.search(r'name="csrf_token" value="([^"]+)"',detail.text).group(1)
    unlock=f'/consultations/{cid}/reponses/{rid}/autoriser-modification'
    assert collaborator_client.post(unlock,data={'csrf_token':token},follow_redirects=False).status_code==403
    assert staff.post(unlock,data={'csrf_token':'invalid'},follow_redirects=False).status_code==403
    assert staff.post(unlock,data={'csrf_token':staff_token},follow_redirects=False).status_code==303
    assert collaborator_client.post(endpoint,data={'choix':'non','csrf_token':token},follow_redirects=False).status_code==303
    assert collaborator_client.post(endpoint,data={'choix':'oui','csrf_token':token},follow_redirects=False).status_code==409
    with main.SessionLocal() as db:
        r=db.get(main.ConsultationReponse,rid)
        assert r.choix=='non' and not r.modification_autorisee



def teardown_module(module):
    client.close()
    main.engine.dispose()
    TEST_DB_DIR.cleanup()



def test_dashboard_formation_filter():
    from sqlalchemy.orm import sessionmaker
    from sqlalchemy import create_engine

    db_path = TEST_DB_PATH.parent / "dashboard_v84.db"
    engine = create_engine(
        "sqlite:///" + db_path.as_posix(),
        connect_args={"check_same_thread": False}
    )

    main.Base.metadata.create_all(engine)
    LocalSession = sessionmaker(bind=engine)

    def override_db():
        with LocalSession() as db:
            yield db

    try:
        with LocalSession() as db:
            formation = main.Categorie(nom="Formation")
            event = main.Categorie(nom="Team Building")
            db.add_all([formation, event])
            db.flush()

            qf = main.Questionnaire(
                titre="Test Formation",
                categorie_id=formation.id
            )
            qe = main.Questionnaire(
                titre="Test Evenement",
                categorie_id=event.id
            )
            db.add_all([qf, qe])
            db.flush()

            db.add(main.Question(
                questionnaire_id=qf.id,
                libelle="Satisfaction",
                type_reponse="note5"
            ))

            people = [
                main.Collaborateur(
                    code=f"V84-{i}",
                    nom=f"Test{i}",
                    prenom="Collaborateur",
                    email=f"v84-{i}@example.test",
                    actif=True
                )
                for i in range(1, 6)
            ]
            db.add_all(people)
            db.flush()

            specs = [
                ("Power BI", formation.id, qf.id,
                 "Certifiante", True, 3, [5, 4]),
                ("Intelligence artificielle", formation.id, qf.id,
                 "Qualifiante", True, 2, [2, 4]),
                ("Gestion du stress", formation.id, qf.id,
                 "Qualifiante", True, 2, []),
                ("Excel", formation.id, qf.id,
                 "Dipl\u00f4mante", False, 1, [4]),
                ("Team Building", event.id, qe.id,
                 None, True, 2, [5])
            ]

            ids = {}

            for title, cat, questionnaire, kind, active, confirmed, scores in specs:
                session = main.SessionFormation(
                    titre=title,
                    categorie_id=cat,
                    questionnaire_id=questionnaire,
                    type_formation=kind,
                    active=active
                )
                db.add(session)
                db.flush()
                ids[title] = session.id

                for i, person in enumerate(people):
                    affectation = main.Affectation(
                        collaborateur_id=person.id,
                        session_id=session.id,
                        beneficie=(
                            True if i < confirmed
                            else None if i == 4
                            else False
                        ),
                        statut=(
                            "\u00c9valu\u00e9e" if i < len(scores)
                            else "\u00c0 \u00e9valuer"
                        )
                    )
                    db.add(affectation)
                    db.flush()

                    if i < len(scores):
                        db.add(main.Reponse(
                            affectation_id=affectation.id,
                            satisfaction_globale=scores[i]
                        ))

            db.commit()

        staff = TestClient(main.app)

        login = staff.post(
            "/auth/staff",
            data={
                "username": "admin",
                "password": TEST_ADMIN_PASSWORD
            },
            follow_redirects=False
        )
        assert login.status_code == 303

        main.app.dependency_overrides[main.get_db] = override_db

        def get_dashboard(session_id=None):
            params = (
                {"session_id": session_id}
                if session_id is not None else {}
            )
            response = staff.get(
                "/dashboard",
                params=params,
                follow_redirects=False
            )
            assert response.status_code == 200
            return response

        global_page = get_dashboard()
        global_kpis = global_page.context["kpis"]

        assert global_kpis["collaborateurs"] == 5
        assert global_kpis["formations"] == 3
        assert global_kpis["sessions"] == 4
        assert global_kpis["affectations"] == 25
        assert global_kpis["recues"] == 6
        assert global_kpis["attente"] == 4
        assert global_kpis["couverture"] == 60.0
        assert global_kpis["participation"] == 60.0
        assert global_kpis["satisfaction"] == 4.0

        available = {
            f.titre for f in
            global_page.context["available_formations"]
        }
        assert available == {
            "Power BI",
            "Intelligence artificielle",
            "Gestion du stress",
            "Excel"
        }

        page = get_dashboard(ids["Power BI"])
        k = page.context["kpis"]

        expected = {
            "collaborateurs": 5,
            "collaborateurs_formes": 3,
            "formations": 1,
            "sessions": 1,
            "couverture": 60.0,
            "participation": 66.7,
            "satisfaction": 4.5,
            "affectations": 5,
            "beneficiaires": 3,
            "participations_confirmees": 3,
            "recues": 2,
            "attente": 1,
            "non_beneficiaires": 1,
            "confirmation_attente": 1,
            "non_formes": 2,
            "departures": 0
        }

        for key, value in expected.items():
            assert k[key] == value, (
                f"KPI {key}: {k[key]} != {value}"
            )

        assert page.context["selected_formation"].id == ids["Power BI"]
        assert page.context["total_typed_evaluations"] == 2
        assert len(page.context["themes"]) == 1
        assert page.context["themes"][0]["satisfaction"] == 4.5
        assert len(page.context["top_sessions"]) == 1
        assert page.context["top_sessions"][0][0] == "Power BI"

        ia = get_dashboard(ids["Intelligence artificielle"])
        assert ia.context["kpis"]["satisfaction"] == 3.0
        assert ia.context["kpis"]["couverture"] == 40.0
        assert ia.context["kpis"]["participation"] == 100.0

        empty = get_dashboard(ids["Gestion du stress"])
        assert empty.context["kpis"]["recues"] == 0
        assert empty.context["kpis"]["attente"] == 2
        assert "Donn\u00e9e indisponible" in empty.text

        archived = get_dashboard(ids["Excel"])
        assert archived.context["selected_formation"].active is False
        assert archived.context["kpis"]["satisfaction"] == 4.0
        assert archived.context["kpis"]["formations"] == 0

        for invalid_id in [999999, ids["Team Building"]]:
            invalid = staff.get(
                "/dashboard",
                params={"session_id": invalid_id},
                follow_redirects=False
            )
            assert invalid.status_code == 303
            assert invalid.headers["location"] == "/dashboard"

        assert get_dashboard().context["kpis"] == global_kpis

        with LocalSession() as db:
            report = main._report_data(db, ids["Power BI"])
            assert report["total_coll"] == 5
            assert report["total_rep"] == 2
            assert report["total_ben"] == 3
            assert report["total_participations"] == 3
            assert report["coverage"] == 60.0
            assert report["participation"] == 66.7
            assert report["avg"] == 4.5
            assert report["total_typed_evaluations"] == 2

        # Excel and PDF export validation
        from io import BytesIO
        from openpyxl import load_workbook

        def get_workbook(session_id=None):
            params = (
                {"session_id": session_id}
                if session_id is not None else {}
            )
            response = staff.get(
                "/export/evaluations.xlsx",
                params=params,
                follow_redirects=False
            )
            assert response.status_code == 200
            assert response.headers["content-type"].startswith(
                "application/vnd.openxmlformats"
            )
            return response, load_workbook(
                BytesIO(response.content),
                data_only=True
            )

        response, wb = get_workbook(ids["Power BI"])

        assert f'FIRSI_formation_{ids["Power BI"]}.xlsx' in (
            response.headers["content-disposition"]
        )

        assert len(wb.sheetnames) == 8

        summary = dict(
            wb["Synthèse"].iter_rows(
                min_row=3, values_only=True
            )
        )

        expected_summary = {
            "Formation": "Power BI",
            "ID session": ids["Power BI"],
            "Collaborateurs actifs": 5,
            "Sessions actives": 1,
            "Sessions Formation": 1,
            "Bénéficiaires uniques confirmés": 3,
            "Participations confirmées": 3,
            "Évaluations reçues": 2,
            "Satisfaction moyenne /5": 4.5,
            "Collaborateurs actifs formés": 3,
            "Taux de couverture (%)": 60.0,
            "Taux de participation (%)": 66.7,
            "Évaluations en attente": 1,
            "Affectations": 5,
            "Participations à confirmer": 1
        }

        for key, value in expected_summary.items():
            assert summary[key] == value, (
                f"Excel KPI {key}: {summary[key]} != {value}"
            )

        expected_rows = {
            "Collaborateurs": 5,
            "Affectations": 5,
            "Évaluations": 2,
            "Réponses détaillées": 0,
            "Sessions": 1,
            "Questionnaires": 1,
            "Questions": 1
        }

        for sheet, count in expected_rows.items():
            assert wb[sheet].max_row - 1 == count

        for row in wb["Affectations"].iter_rows(
            min_row=2, values_only=True
        ):
            assert row[2] == "Power BI"

        for row in wb["Évaluations"].iter_rows(
            min_row=2, values_only=True
        ):
            assert row[3] == "Power BI"

        assert wb["Sessions"]["A2"].value == "Power BI"
        wb.close()

        _, wb = get_workbook(ids["Gestion du stress"])
        summary = dict(
            wb["Synthèse"].iter_rows(
                min_row=3, values_only=True
            )
        )
        assert summary["Satisfaction moyenne /5"] == "Donnée indisponible"
        assert wb["Évaluations"].max_row == 1
        wb.close()

        _, wb = get_workbook(ids["Excel"])
        summary = dict(
            wb["Synthèse"].iter_rows(
                min_row=3, values_only=True
            )
        )
        assert summary["Statut"] == "Archivée"
        assert summary["Satisfaction moyenne /5"] == 4.0
        wb.close()

        response, wb = get_workbook()
        assert "FIRSI_donnees_evaluations.xlsx" in (
            response.headers["content-disposition"]
        )
        assert wb["Affectations"].max_row == 26
        assert wb["Évaluations"].max_row == 7
        assert wb["Sessions"].max_row == 6
        wb.close()

        # PDF generation for every valid training
        for title in [
            "Power BI",
            "Intelligence artificielle",
            "Gestion du stress",
            "Excel"
        ]:
            sid = ids[title]
            pdf = staff.get(
                "/export/rapport.pdf",
                params={"session_id": sid},
                follow_redirects=False
            )
            assert pdf.status_code == 200
            assert pdf.headers["content-type"].startswith(
                "application/pdf"
            )
            assert pdf.content.startswith(b"%PDF-")
            assert f"FIRSI_dashboard_formation_{sid}.pdf" in (
                pdf.headers["content-disposition"]
            )

        # Invalid identifiers and access control
        guest = TestClient(main.app)

        for endpoint in [
            "/export/evaluations.xlsx",
            "/export/rapport.pdf"
        ]:
            for invalid_id in [999999, ids["Team Building"]]:
                invalid = staff.get(
                    endpoint,
                    params={"session_id": invalid_id},
                    follow_redirects=False
                )
                assert invalid.status_code == 303
                assert invalid.headers["location"] == "/dashboard"

            denied = guest.get(
                endpoint,
                params={"session_id": ids["Power BI"]},
                follow_redirects=False
            )
            assert denied.status_code in (303, 401, 403)

        guest.close()
        staff.close()


    finally:
        main.app.dependency_overrides.pop(main.get_db, None)
        engine.dispose()
