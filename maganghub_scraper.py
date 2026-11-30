#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MagangHub participant profile exporter
- Opens the Kemnaker login page in a visible Chromium browser.
- User completes login/OTP/CAPTCHA manually.
- Opens the organizer selection page and observes GraphQL responses for application IDs.
- Fetches each application detail through the same authenticated browser session.
- Exports the requested participant fields to Excel and JSON.

IMPORTANT:
1. Use only with an account and participant data you are authorized to access.
2. Do not share your Bearer token/cookies. The token pasted into chat should be treated
   as exposed: log out/revoke the session and sign in again before running this script.
3. This script does not bypass CAPTCHA, MFA, access controls, or pagination restrictions.
"""

from __future__ import annotations

import asyncio
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from playwright.async_api import async_playwright, Request, Response
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


LOGIN_URL = "https://account.kemnaker.go.id/auth/login"
SELECTION_URL = "https://organizer.maganghub.kemnaker.go.id/apps/selection"
GRAPHQL_URL = "https://hasura.kemnaker.go.id/maganghub/v1/graphql"

# The detail query is based on the GraphQL request supplied by the user.
DETAIL_QUERY = r"""
query ($id: uuid!) {
  mh_applications_by_pk(id: $id) {
    id user_id participant_id vacancy_id batch_id organizer_id status
    submitted_at created_at
    vacancy { id position_name }
    user { id name email }
    pddikti_verification {
      status education_level student_name university_name study_program gpa graduation_date
    }
    prohub_user {
      id name email
      profile {
        about address phone domicile_address domicile_postal_code
        domicile_region { name }
        educations {
          grade start_year finish_year
          school { name }
          graduate { name }
          study_field { name }
        }
        job_experiences {
          job_type start_month start_year finish_month finish_year description
          company { name }
          job { name }
        }
        profile_skills { skill { name } }
        profile_languages { language { name } proficiency { name } }
        certifications {
          issued_month issued_year expire_month expire_year scoring verified
          certification_institution { name }
          certification_program { name }
        }
        achievements { name organizer description achieved_at_month achieved_at_year }
        trainings {
          start_month start_year finish_month finish_year description verified
          training_center { name }
          training_program { name }
        }
      }
    }
  }
}
"""


def clean(value: Any) -> str:
    """Convert nested values to readable Excel cell text."""
    if value is None:
        return ""
    if isinstance(value, (str, int, float, bool)):
        return str(value)
    if isinstance(value, list):
        return "; ".join(x for x in (clean(v) for v in value) if x)
    if isinstance(value, dict):
        return "; ".join(f"{k}: {clean(v)}" for k, v in value.items() if v is not None)
    return str(value)


def month_year(month: Any, year: Any) -> str:
    if not month and not year:
        return ""
    return f"{str(month).zfill(2) if month else ''}/{year or ''}".strip("/")


def get_name(obj: Any, *path: str) -> str:
    cur = obj
    for key in path:
        if not isinstance(cur, dict):
            return ""
        cur = cur.get(key)
    if isinstance(cur, dict):
        return clean(cur.get("name"))
    return clean(cur)


def collect_application_ids(obj: Any) -> set[str]:
    """
    Find UUID-like values specifically under application-shaped objects.
    GraphQL list response shapes may differ, so recurse through common keys.
    """
    found: set[str] = set()
    uuid_re = re.compile(
        r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
    )

    def walk(node: Any, parent_key: str = "") -> None:
        if isinstance(node, dict):
            # Application objects commonly expose participant_id + status or selection.
            looks_like_application = (
                "participant_id" in node
                or "selection" in node
                or "vacancy_id" in node
            )
            candidate = node.get("id")
            if looks_like_application and isinstance(candidate, str) and uuid_re.match(candidate):
                found.add(candidate)
            for key, value in node.items():
                walk(value, key)
        elif isinstance(node, list):
            for item in node:
                walk(item, parent_key)

    walk(obj)
    return found


def flatten_application(app: dict[str, Any]) -> dict[str, str]:
    pddikti = app.get("pddikti_verification") or {}
    prohub = app.get("prohub_user") or {}
    profile = prohub.get("profile") or {}
    educations = profile.get("educations") or []

    # Prefer verified PDDikti data when present; otherwise use profile education.
    university = pddikti.get("university_name") or "; ".join(
        filter(None, (get_name(e, "school") for e in educations))
    )
    study_program = pddikti.get("study_program") or "; ".join(
        filter(None, (get_name(e, "study_field") for e in educations))
    )
    gpa = pddikti.get("gpa")
    if gpa in (None, ""):
        gpa = "; ".join(filter(None, (clean(e.get("grade")) for e in educations)))

    experiences = []
    for item in profile.get("job_experiences") or []:
        company = get_name(item, "company")
        job = get_name(item, "job")
        period = f"{month_year(item.get('start_month'), item.get('start_year'))} - "
        period += month_year(item.get("finish_month"), item.get("finish_year")) or "Sekarang"
        desc = clean(item.get("description"))
        line = " | ".join(x for x in [job, company, period, desc] if x)
        if line:
            experiences.append(line)

    skills = [
        get_name(item, "skill")
        for item in (profile.get("profile_skills") or [])
    ]
    languages = []
    for item in profile.get("profile_languages") or []:
        language = get_name(item, "language")
        level = get_name(item, "proficiency")
        languages.append(" - ".join(x for x in [language, level] if x))

    certifications = []
    for item in profile.get("certifications") or []:
        name = get_name(item, "certification_program")
        institution = get_name(item, "certification_institution")
        period = month_year(item.get("issued_month"), item.get("issued_year"))
        expiry = month_year(item.get("expire_month"), item.get("expire_year"))
        line = " | ".join(x for x in [
            name, institution, f"Terbit: {period}" if period else "",
            f"Kedaluwarsa: {expiry}" if expiry else "",
            f"Nilai: {item.get('scoring')}" if item.get("scoring") not in (None, "") else "",
            f"Terverifikasi: {item.get('verified')}" if item.get("verified") is not None else "",
        ] if x)
        if line:
            certifications.append(line)

    trainings = []
    for item in profile.get("trainings") or []:
        name = get_name(item, "training_program")
        center = get_name(item, "training_center")
        start = month_year(item.get("start_month"), item.get("start_year"))
        finish = month_year(item.get("finish_month"), item.get("finish_year"))
        line = " | ".join(x for x in [
            name, center, f"{start} - {finish}" if start or finish else "",
            clean(item.get("description")),
            f"Terverifikasi: {item.get('verified')}" if item.get("verified") is not None else "",
        ] if x)
        if line:
            trainings.append(line)

    achievements = []
    for item in profile.get("achievements") or []:
        date = month_year(item.get("achieved_at_month"), item.get("achieved_at_year"))
        line = " | ".join(x for x in [
            clean(item.get("name")), clean(item.get("organizer")), date,
            clean(item.get("description"))
        ] if x)
        if line:
            achievements.append(line)

    name = (
        (app.get("user") or {}).get("name")
        or prohub.get("name")
        or pddikti.get("student_name")
        or ""
    )
    domicile = profile.get("domicile_address") or profile.get("address") or ""
    region = get_name(profile, "domicile_region")
    postal = profile.get("domicile_postal_code")
    domicile_parts = [clean(domicile), region, clean(postal)]
    domicile = ", ".join(x for x in domicile_parts if x)

    return {
        "Nama": clean(name),
        "Perguruan Tinggi": clean(university),
        "Program Studi": clean(study_program),
        "IPK": clean(gpa),
        "Domisili": domicile,
        "Telepon": clean(profile.get("phone")),
        "Pengalaman Kerja": clean(experiences),
        "Keahlian": clean(skills),
        "Bahasa": clean(languages),
        "Sertifikasi": clean(certifications),
        "Pelatihan": clean(trainings),
        "Prestasi": clean(achievements),
        "Status PDDikti": clean(pddikti.get("status")),
        "Posisi Dilamar": get_name(app, "vacancy", "position_name"),
        "Status Lamaran": clean(app.get("status")),
        "Application ID": clean(app.get("id")),
    }


async def main() -> None:
    print("=" * 72)
    print("MAGANGHUB - EXPORT PROFIL PESERTA")
    print("=" * 72)
    print("Browser akan dibuka. Login manual termasuk OTP/CAPTCHA jika diminta.")
    print("Jangan menyalin atau membagikan token/cookie sesi kepada siapa pun.\n")

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        context = await browser.new_context()
        page = await context.new_page()

        observed_ids: set[str] = set()
        auth_header: str | None = None
        graphql_seen = 0

        def on_request(request: Request) -> None:
            nonlocal auth_header
            if GRAPHQL_URL in request.url:
                headers = request.headers
                value = headers.get("authorization")
                if value and value.lower().startswith("bearer "):
                    auth_header = value

        async def on_response(response: Response) -> None:
            nonlocal graphql_seen
            if GRAPHQL_URL not in response.url:
                return
            graphql_seen += 1
            try:
                payload = await response.json()
                observed_ids.update(collect_application_ids(payload))
            except Exception:
                pass

        page.on("request", on_request)
        page.on("response", on_response)

        await page.goto(LOGIN_URL, wait_until="domcontentloaded")
        print("1) Silakan login pada browser yang terbuka.")
        print("   Selesaikan seluruh redirect sampai halaman organizer/SiapKerja selesai dimuat.")
        input("   Setelah login benar-benar selesai, tekan ENTER di terminal ini... ")

        # Authentication may continue through siapkerja.naker.go.id using a
        # redirect containing an OAuth token in the URL fragment. Do not race
        # that redirect with an immediate page.goto().
        print("\n   Menunggu proses redirect autentikasi selesai...")
        try:
            await page.wait_for_load_state("domcontentloaded", timeout=20000)
        except Exception:
            pass
        try:
            await page.wait_for_load_state("networkidle", timeout=12000)
        except Exception:
            # Some sites keep long-polling/network requests open; that is OK.
            pass
        await page.wait_for_timeout(2500)

        # Navigate using commit first, then wait for the destination document.
        # If the SSO flow interrupts navigation, wait and retry once.
        try:
            await page.goto(SELECTION_URL, wait_until="commit", timeout=45000)
        except Exception as exc:
            print(f"   Navigasi pertama tertunda oleh redirect SSO: {type(exc).__name__}")
            await page.wait_for_timeout(4000)
            await page.goto(SELECTION_URL, wait_until="commit", timeout=45000)

        try:
            await page.wait_for_load_state("domcontentloaded", timeout=30000)
        except Exception:
            pass
        await page.wait_for_timeout(5000)

        # If the app redirected back to SSO/login, stop with an actionable
        # message rather than closing the browser with cascading TargetClosed errors.
        current_url = page.url.lower()
        if "auth/login" in current_url or "account.kemnaker.go.id" in current_url:
            raise RuntimeError(
                "Sesi login belum terhubung ke organizer. Pastikan login selesai "
                "di browser, lalu jalankan ulang script."
            )

        print(f"   URL aktif: {page.url.split('#')[0]}")
        print("\n2) Halaman seleksi dibuka.")
        print("   Tunggu data termuat. Jika ada pagination, buka halaman berikutnya satu per satu.")
        print("   Jika daftar memakai infinite scroll, scroll sampai seluruh peserta termuat.")
        input("   Setelah seluruh halaman daftar yang diperlukan sudah dibuka/termuat, tekan ENTER... ")

        # Allow pending response handlers to finish.
        await page.wait_for_timeout(1500)

        # Optional explicit IDs file, one application UUID per line.
        ids_file = Path("application_ids.txt")
        if ids_file.exists():
            for line in ids_file.read_text(encoding="utf-8").splitlines():
                candidate = line.strip()
                if candidate and not candidate.startswith("#"):
                    observed_ids.add(candidate)

        print(f"\nGraphQL responses observed: {graphql_seen}")
        print(f"Application IDs detected: {len(observed_ids)}")

        if not observed_ids:
            print(
                "\nTidak ditemukan application ID dari response daftar. "
                "Pastikan daftar peserta sudah termuat dan klik halaman pagination. "
                "Alternatif: buat application_ids.txt berisi satu application UUID per baris."
            )
            await browser.close()
            return

        if not auth_header:
            print("Header Bearer tidak terdeteksi. Pastikan halaman memanggil GraphQL setelah login.")
            await browser.close()
            return

        print("\n3) Mengambil profil detail satu per satu...")
        results: list[dict[str, str]] = []
        errors: list[dict[str, str]] = []

        # Use authenticated browser context; do not persist token to disk.
        for index, app_id in enumerate(sorted(observed_ids), start=1):
            try:
                response = await context.request.post(
                    GRAPHQL_URL,
                    headers={
                        "authorization": auth_header,
                        "content-type": "application/json",
                        "origin": "https://organizer.maganghub.kemnaker.go.id",
                        "referer": "https://organizer.maganghub.kemnaker.go.id/",
                    },
                    data={
                        "query": DETAIL_QUERY,
                        "variables": {"id": app_id},
                    },
                    timeout=60000,
                )
                if response.status != 200:
                    errors.append({"Application ID": app_id, "Error": f"HTTP {response.status}"})
                    print(f"  [{index}/{len(observed_ids)}] Gagal HTTP {response.status}: {app_id}")
                    continue

                payload = await response.json()
                if payload.get("errors"):
                    errors.append({
                        "Application ID": app_id,
                        "Error": json.dumps(payload["errors"], ensure_ascii=False),
                    })
                    print(f"  [{index}/{len(observed_ids)}] GraphQL error: {app_id}")
                    continue

                app = (payload.get("data") or {}).get("mh_applications_by_pk")
                if not app:
                    errors.append({"Application ID": app_id, "Error": "Data application tidak ditemukan"})
                    continue

                results.append(flatten_application(app))
                print(f"  [{index}/{len(observed_ids)}] OK - {results[-1]['Nama']}")
                # Gentle pacing to avoid stressing the service.
                await page.wait_for_timeout(350)

            except Exception as exc:
                errors.append({"Application ID": app_id, "Error": str(exc)})
                print(f"  [{index}/{len(observed_ids)}] Error: {exc}")

        if not results:
            print("\nTidak ada profil berhasil diambil.")
            if errors:
                Path("maganghub_errors.json").write_text(
                    json.dumps(errors, ensure_ascii=False, indent=2), encoding="utf-8"
                )
            await browser.close()
            return

        OUTPUT_DIR = Path(r"D:\Script Python\maganghub\output")
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        xlsx_path = OUTPUT_DIR / f"maganghub_peserta_{timestamp}.xlsx"
        json_path = OUTPUT_DIR / f"maganghub_peserta_{timestamp}.json"

        headers = list(results[0].keys())
        wb = Workbook()
        ws = wb.active
        ws.title = "Data Peserta"
        ws.append(headers)
        for row in results:
            ws.append([row.get(h, "") for h in headers])

        header_fill = PatternFill("solid", fgColor="1F4E78")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 30

        for col_idx, header in enumerate(headers, start=1):
            values = [str(ws.cell(r, col_idx).value or "") for r in range(2, ws.max_row + 1)]
            max_len = max([len(header)] + [min(len(v), 70) for v in values])
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 14), 55)
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row_idx, col_idx).alignment = Alignment(vertical="top", wrap_text=True)

        wb.save(xlsx_path)
        json_path.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")

        if errors:
            Path(f"maganghub_errors_{timestamp}.json").write_text(
                json.dumps(errors, ensure_ascii=False, indent=2), encoding="utf-8"
            )

        print("\nSelesai.")
        print(f"Excel : {xlsx_path.resolve()}")
        print(f"JSON  : {json_path.resolve()}")
        print(f"Berhasil: {len(results)} | Gagal: {len(errors)}")

        await browser.close()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\nDihentikan oleh pengguna.")
        sys.exit(130)
