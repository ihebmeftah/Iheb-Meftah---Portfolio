#!/usr/bin/env python3
"""ATS-friendly CVs for Iheb Meftah. Facts come from his existing resume, GitHub, and public LinkedIn."""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from reportlab.lib.colors import HexColor, white
from reportlab.lib.enums import TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    Image,
    KeepTogether,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

ROOT = Path("/Users/maalejahmed/Desktop/websiteportfilio/cv")
PHOTO = ROOT / "iheb.jpg"
FONT = "/System/Library/Fonts/Supplemental/Arial.ttf"
FONT_BOLD = "/System/Library/Fonts/Supplemental/Arial Bold.ttf"

pdfmetrics.registerFont(TTFont("Arial", FONT))
pdfmetrics.registerFont(TTFont("Arial-Bold", FONT_BOLD))
# Without the family mapping, <b> inside paragraphs renders as regular text.
pdfmetrics.registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial", boldItalic="Arial-Bold")

INK = HexColor("#1C1C1C")
MUTED = HexColor("#3F3F3F")
BLUE = HexColor("#0B3A82")
LINE = HexColor("#D5D8DE")
RULE = HexColor("#0B3A82")

EMAIL = "ihebmeftah666@gmail.com"
PHONE = "+49 155 11063642"
LINKEDIN = "https://www.linkedin.com/in/ihebmeftah666/"
GITHUB = "https://github.com/ihebmeftah"
PORTFOLIO = "https://ihebportfolio.web.app"
PROJECT_NAME_MM = 34


def esc(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


# ---------------------------------------------------------------------------
# Content. Job titles and dates match the July 2026 resume. Degree years
# match the public LinkedIn education entry. No language level is invented
# beyond Arabic (native) and English (working language of the source CV).
# ---------------------------------------------------------------------------

PROFILES = {
    "en_flutter": (
        "Mobile developer in Germany, looking for a new position and a new way to contribute. "
        "I ship Flutter applications for iOS and Android, from the first feature through release, "
        "and I also work with Java and system design. At EdTrust I led EdTeacher, EdManager, EdStudent, and EdParent."
        " I use AI coding agents (Claude Code, Cursor, GitHub Copilot) in a structured way: clear project rules, tests, and code review."
    ),
    "en_general": (
        "Software engineer in Germany, looking for a new position and a new way to contribute on a product team. "
        "I design mobile products and the services behind them, with Java, system design, Flutter, and REST. "
        "At EdTrust I led EdTeacher, EdManager, EdStudent, and EdParent."
        " I use AI coding agents (Claude Code, Cursor, GitHub Copilot) in a structured way: clear project rules, tests, and code review."
    ),
    "de_flutter": (
        "Mobile-Entwickler in Deutschland, auf der Suche nach einer neuen Position und einem neuen Beitrag. "
        "Ich liefere Flutter-Anwendungen für iOS und Android, von der Funktion bis zum Release, "
        "und bringe auch Java und Systemdesign mit. Bei EdTrust habe ich EdTeacher, EdManager, EdStudent und EdParent geleitet."
        " Mit KI-Agenten (Claude Code, Cursor, GitHub Copilot) arbeite ich strukturiert: mit klaren Projektregeln, Tests und Code-Reviews."
    ),
    "de_general": (
        "Softwareentwickler in Deutschland, auf der Suche nach einer neuen Position und einem neuen Beitrag im Produktteam. "
        "Ich entwerfe mobile Produkte und die Dienste dahinter, mit Java, Systemdesign, Flutter und REST. "
        "Bei EdTrust habe ich EdTeacher, EdManager, EdStudent und EdParent geleitet."
        " Mit KI-Agenten (Claude Code, Cursor, GitHub Copilot) arbeite ich strukturiert: mit klaren Projektregeln, Tests und Code-Reviews."
    ),
}

ROLES = {
    "en_flutter": "Flutter Mobile Engineer",
    "en_general": "Software Engineer",
    "de_flutter": "Flutter-Entwickler / Mobile Engineer",
    "de_general": "Softwareentwickler / Software Engineer",
}

JOBS = {
    "en_flutter": [
        {
            "title": "Flutter Lead (Full-time)",
            "org": "EdTrust, Tunis",
            "dates": "July 2024 – Present",
            "text": (
                "Full-time Flutter lead, working hybrid. Led development and deployment of EdTeacher, "
                "EdManager, EdStudent, and EdParent. These apps are used by thousands of teachers, students, "
                "administrators, and parents for school communication and monitoring. The work covers system "
                "design, a scalable architecture, Flutter, GetX, Firebase, CI/CD, and API integrations, "
                "through release on iOS and Android."
            ),
        },
        {
            "title": "Flutter Developer (Part-time)",
            "org": "EdTrust, Tunis",
            "dates": "September 2022 – July 2024",
            "text": (
                "Part-time Flutter developer, working remotely, on the EdTrust applications. Built features, "
                "connected APIs, and supported releases on iOS and Android."
            ),
        },
        {
            "title": "Flutter Intern",
            "org": "EdTrust, Tunis",
            "dates": "June 2022 – August 2022",
            "text": (
                "Flutter developer intern on the mobile team. Contributed to Flutter applications for "
                "teachers, students, parents, and school administrators."
            ),
        },
        {
            "title": "Mobile Developer (Contract)",
            "org": "Invertech",
            "dates": "September 2024 – July 2026",
            "text": (
                "Built an inventory application that keeps working online and offline. It scans barcodes, "
                "tracks missions in real time, and stays in sync through REST APIs, local storage, and "
                "live communication."
            ),
        },
        {
            "title": "Mobile Developer (Contract)",
            "org": "Azombwe",
            "dates": "January 2024 – June 2024",
            "text": (
                "Developed an education app of interactive quizzes on African culture, together with the "
                "British Council. Designed the interface and connected it to Firebase and REST APIs."
            ),
        },
        {
            "title": "Mobile Developer Intern",
            "org": "Rooly",
            "dates": "February 2023 – August 2023",
            "text": (
                "Worked on a roadside-assistance application that connects drivers with nearby service "
                "providers. Added geolocation, maps, authentication, and the API integration that supports "
                "those interactions in real time."
            ),
        },
    ],
    "en_general": [
        {
            "title": "Flutter Lead (Full-time)",
            "org": "EdTrust, Tunis",
            "dates": "July 2024 – Present",
            "text": (
                "Full-time Flutter lead, working hybrid, for EdTeacher, EdManager, EdStudent, and EdParent. "
                "These applications are used by thousands of teachers, students, administrators, and parents. "
                "Owns system design and the application architecture, connects Firebase and external APIs, "
                "and runs CI/CD so features ship on iOS and Android."
            ),
        },
        {
            "title": "Flutter Developer (Part-time)",
            "org": "EdTrust, Tunis",
            "dates": "September 2022 – July 2024",
            "text": (
                "Part-time Flutter developer, working remotely, on the same applications. Shipped features "
                "against REST and Firebase and supported the architecture used for iOS and Android releases."
            ),
        },
        {
            "title": "Flutter Intern",
            "org": "EdTrust, Tunis",
            "dates": "June 2022 – August 2022",
            "text": (
                "Flutter developer intern. Contributed to production applications for teachers, students, "
                "parents, and school administrators."
            ),
        },
        {
            "title": "Mobile Developer (Contract)",
            "org": "Invertech",
            "dates": "September 2024 – July 2026",
            "text": (
                "Delivered an inventory product with offline synchronization, barcode scanning, and live "
                "mission tracking. The client talks to REST APIs, keeps data locally, and updates through "
                "real-time communication."
            ),
        },
        {
            "title": "Mobile Developer (Contract)",
            "org": "Azombwe",
            "dates": "January 2024 – June 2024",
            "text": (
                "Built an education product of interactive quizzes on African culture, with the British "
                "Council. Implemented the interface and connected the client to Firebase and REST APIs."
            ),
        },
        {
            "title": "Mobile Developer Intern",
            "org": "Rooly",
            "dates": "February 2023 – August 2023",
            "text": (
                "Implemented features for a roadside-assistance service that matches drivers with nearby "
                "providers. The work added authentication, geolocation, maps, and the API layer behind them."
            ),
        },
    ],
    "de_flutter": [
        {
            "title": "Flutter Lead (Vollzeit)",
            "org": "EdTrust, Tunis",
            "dates": "Juli 2024 – heute",
            "text": (
                "Flutter Lead in Vollzeit, hybrid. Leitung der Entwicklung und Auslieferung von EdTeacher, "
                "EdManager, EdStudent und EdParent. Die Apps nutzen Tausende Lehrkräfte, Schüler, "
                "Schulverwalter und Eltern für Kommunikation und Betreuung. Die Arbeit umfasst Systemdesign, "
                "eine skalierbare Architektur, Flutter, GetX, Firebase, CI/CD und API-Anbindungen bis zum "
                "Release für iOS und Android."
            ),
        },
        {
            "title": "Flutter-Entwickler (Teilzeit)",
            "org": "EdTrust, Tunis",
            "dates": "September 2022 – Juli 2024",
            "text": (
                "Flutter-Entwickler in Teilzeit, remote, an den EdTrust-Anwendungen. Funktionen entwickelt, "
                "APIs angebunden und Releases für iOS und Android unterstützt."
            ),
        },
        {
            "title": "Flutter-Praktikant",
            "org": "EdTrust, Tunis",
            "dates": "Juni 2022 – August 2022",
            "text": (
                "Flutter-Entwickler im Praktikum im mobilen Team. An Flutter-Anwendungen für Lehrkräfte, "
                "Schüler, Eltern und die Schulverwaltung mitgearbeitet."
            ),
        },
        {
            "title": "Mobile-Entwickler (Vertrag)",
            "org": "Invertech",
            "dates": "September 2024 – Juli 2026",
            "text": (
                "Eine Inventar-Anwendung entwickelt, die online und offline nutzbar bleibt. Sie erfasst "
                "Barcodes, verfolgt Einsätze in Echtzeit und hält die Daten über REST-APIs, lokale "
                "Speicherung und Echtzeitkommunikation synchron."
            ),
        },
        {
            "title": "Mobile-Entwickler (Vertrag)",
            "org": "Azombwe",
            "dates": "Januar 2024 – Juni 2024",
            "text": (
                "Eine Lernanwendung mit interaktiven Quiz zu afrikanischer Kultur entwickelt, gemeinsam mit "
                "dem British Council. Die Oberfläche wurde gestaltet und an Firebase sowie REST-APIs angebunden."
            ),
        },
        {
            "title": "Mobile-Entwickler (Praktikum)",
            "org": "Rooly",
            "dates": "Februar 2023 – August 2023",
            "text": (
                "Funktionen einer Pannenhilfe-App umgesetzt, die Fahrer mit nahe gelegenen Dienstleistern "
                "verbindet. Geolokalisierung, Karten, Authentifizierung und die API-Anbindung ermöglichen "
                "die Interaktion in Echtzeit."
            ),
        },
    ],
    "de_general": [
        {
            "title": "Flutter Lead (Vollzeit)",
            "org": "EdTrust, Tunis",
            "dates": "Juli 2024 – heute",
            "text": (
                "Flutter Lead in Vollzeit, hybrid, für EdTeacher, EdManager, EdStudent und EdParent. Die "
                "Anwendungen nutzen Tausende Lehrkräfte, Schüler, Schulverwalter und Eltern. Verantwortet "
                "Systemdesign und die Anwendungsarchitektur, bindet Firebase und externe APIs an und setzt "
                "CI/CD auf, damit Funktionen für iOS und Android ausgeliefert werden."
            ),
        },
        {
            "title": "Flutter-Entwickler (Teilzeit)",
            "org": "EdTrust, Tunis",
            "dates": "September 2022 – Juli 2024",
            "text": (
                "Flutter-Entwickler in Teilzeit, remote, für dieselben Anwendungen. Funktionen über REST und "
                "Firebase geliefert und die Architektur für Releases auf iOS und Android unterstützt."
            ),
        },
        {
            "title": "Flutter-Praktikant",
            "org": "EdTrust, Tunis",
            "dates": "Juni 2022 – August 2022",
            "text": (
                "Flutter-Entwickler im Praktikum. An produktiven Anwendungen für Lehrkräfte, Schüler, "
                "Eltern und die Schulverwaltung mitgearbeitet."
            ),
        },
        {
            "title": "Mobile-Entwickler (Vertrag)",
            "org": "Invertech",
            "dates": "September 2024 – Juli 2026",
            "text": (
                "Ein Inventarprodukt mit Offline-Synchronisation, Barcode-Erfassung und Live-Einsatzverfolgung "
                "geliefert. Der Client spricht mit REST-APIs, hält Daten lokal und aktualisiert sie über "
                "Echtzeitkommunikation."
            ),
        },
        {
            "title": "Mobile-Entwickler (Vertrag)",
            "org": "Azombwe",
            "dates": "Januar 2024 – Juni 2024",
            "text": (
                "Eine Lernanwendung mit interaktiven Quiz zu afrikanischer Kultur aufgebaut, gemeinsam mit "
                "dem British Council. Die Oberfläche wurde umgesetzt und der Client an Firebase und REST-APIs angebunden."
            ),
        },
        {
            "title": "Mobile-Entwickler (Praktikum)",
            "org": "Rooly",
            "dates": "Februar 2023 – August 2023",
            "text": (
                "Produktfunktionen eines Pannenhilfe-Dienstes umgesetzt, der Fahrer an nahe Anbieter vermittelt. "
                "Dazu kamen Authentifizierung, Geolokalisierung, Karten und die dazugehörige API-Anbindung."
            ),
        },
    ],
}

EDU = {
    "en": (
        "Engineer's degree, Computer Software Engineering",
        "TEK-UP University of Digital Sciences, Ariana, Tunisia",
        "2023 – 2026",
    ),
    "de": (
        "Ingenieurdiplom, Computer Software Engineering",
        "TEK-UP University of Digital Sciences, Ariana, Tunesien",
        "2023 – 2026",
    ),
}

# One line per project: name, what it is, main technologies, repository.
PROJECTS = {
    "en_flutter": [
        (
            "Taskflow",
            "Team workspace with real-time inbox and permissions",
            "Relic, Flutter, PostgreSQL, Redis",
            "https://github.com/ihebmeftah/play_with_relic",
        ),
        (
            "DAW Music Maker",
            "Collaborative music studio (in progress)",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/daw_music_maker",
        ),
        (
            "Sip & Sync POS",
            "Multi-location café POS, Serverpod Flutter Hackathon",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/sip_sync",
        ),
        (
            "E-commerce App",
            "Online store for mobile and web",
            "Flutter, GetX, Firebase, MVC",
            "https://github.com/ihebmeftah/E-commerce-Full-App-Web-Getx---Firebase-Mvc",
        ),
        (
            "Movies Apps",
            "Cross-platform client and native iOS app",
            "Ionic, TypeScript, SwiftUI",
            "https://github.com/ihebmeftah/movies_ionic_project",
        ),
    ],
    "en_general": [
        (
            "Taskflow",
            "Team workspace with real-time inbox and permissions",
            "Relic, Flutter, PostgreSQL, Redis",
            "https://github.com/ihebmeftah/play_with_relic",
        ),
        (
            "DAW Music Maker",
            "Collaborative music studio (in progress)",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/daw_music_maker",
        ),
        (
            "Sip & Sync POS",
            "Multi-location café POS, Serverpod Flutter Hackathon",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/sip_sync",
        ),
        (
            "GraphQL API",
            "Backend service with a GraphQL interface",
            "NestJS, TypeScript, GraphQL",
            "https://github.com/ihebmeftah/nest_graphql",
        ),
        (
            "E-commerce App",
            "Online store for mobile and web",
            "Flutter, GetX, Firebase, MVC",
            "https://github.com/ihebmeftah/E-commerce-Full-App-Web-Getx---Firebase-Mvc",
        ),
        (
            "Movies Apps",
            "Cross-platform client and native iOS app",
            "Ionic, TypeScript, SwiftUI",
            "https://github.com/ihebmeftah/movieapp_ios_swiftui",
        ),
    ],
    "de_flutter": [
        (
            "Taskflow",
            "Team-Workspace mit Echtzeit-Postfach und Rechten",
            "Relic, Flutter, PostgreSQL, Redis",
            "https://github.com/ihebmeftah/play_with_relic",
        ),
        (
            "DAW Music Maker",
            "Kollaboratives Musikstudio (in Entwicklung)",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/daw_music_maker",
        ),
        (
            "Sip & Sync POS",
            "Kassensystem für Cafés, Serverpod Flutter Hackathon",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/sip_sync",
        ),
        (
            "E-Commerce-App",
            "Onlineshop für Mobile und Web",
            "Flutter, GetX, Firebase, MVC",
            "https://github.com/ihebmeftah/E-commerce-Full-App-Web-Getx---Firebase-Mvc",
        ),
        (
            "Film-Apps",
            "Plattformübergreifender Client und native iOS-App",
            "Ionic, TypeScript, SwiftUI",
            "https://github.com/ihebmeftah/movies_ionic_project",
        ),
    ],
    "de_general": [
        (
            "Taskflow",
            "Team-Workspace mit Echtzeit-Postfach und Rechten",
            "Relic, Flutter, PostgreSQL, Redis",
            "https://github.com/ihebmeftah/play_with_relic",
        ),
        (
            "DAW Music Maker",
            "Kollaboratives Musikstudio (in Entwicklung)",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/daw_music_maker",
        ),
        (
            "Sip & Sync POS",
            "Kassensystem für Cafés, Serverpod Flutter Hackathon",
            "Flutter, Serverpod",
            "https://github.com/ihebmeftah/sip_sync",
        ),
        (
            "GraphQL-API",
            "Backend-Dienst mit GraphQL-Schnittstelle",
            "NestJS, TypeScript, GraphQL",
            "https://github.com/ihebmeftah/nest_graphql",
        ),
        (
            "E-Commerce-App",
            "Onlineshop für Mobile und Web",
            "Flutter, GetX, Firebase, MVC",
            "https://github.com/ihebmeftah/E-commerce-Full-App-Web-Getx---Firebase-Mvc",
        ),
        (
            "Film-Apps",
            "Plattformübergreifender Client und native iOS-App",
            "Ionic, TypeScript, SwiftUI",
            "https://github.com/ihebmeftah/movieapp_ios_swiftui",
        ),
    ],
}

SKILLS = {
    "en_flutter": [
        ("Mobile", "Flutter, Dart, GetX, BLoC, SwiftUI, iOS, Android"),
        ("Data and APIs", "Firebase, REST APIs, Serverpod, Relic, Shelf, Frog, Redis, offline synchronization, local storage"),
        ("Product features", "Barcode scanning, geolocation, maps, authentication, real-time updates"),
        ("Engineering", "CI/CD, Git, GitHub, scalable app architecture"),
        ("Also used", "Java, system design, software architecture, TypeScript, NestJS, Express, Angular, Ionic, PostgreSQL, MongoDB"),
        ("AI-assisted development", "Claude Code, Cursor, GitHub Copilot, project rules, custom skills, MCP servers"),
    ],
    "en_general": [
        ("Languages", "Java, Dart, TypeScript, JavaScript"),
        ("Architecture", "System design, software architecture, API design"),
        ("Mobile", "Flutter, GetX, BLoC, SwiftUI, Ionic, iOS, Android"),
        ("Backend", "NestJS, Express, Serverpod, Relic, Shelf, Frog, REST APIs, GraphQL"),
        ("Data", "PostgreSQL, MongoDB, Redis, Firebase, local storage, offline synchronization"),
        ("Engineering", "CI/CD, Git, GitHub, authentication, real-time communication"),
        ("AI-assisted development", "Claude Code, Cursor, GitHub Copilot, project rules, custom skills, MCP servers"),
    ],
    "de_flutter": [
        ("Mobile", "Flutter, Dart, GetX, BLoC, SwiftUI, iOS, Android"),
        ("Daten und APIs", "Firebase, REST-APIs, Serverpod, Relic, Shelf, Frog, Redis, Offline-Synchronisation, lokale Speicherung"),
        ("Produktfunktionen", "Barcode-Erfassung, Geolokalisierung, Karten, Authentifizierung, Echtzeitdaten"),
        ("Engineering", "CI/CD, Git, GitHub, skalierbare App-Architektur"),
        ("Weitere Praxis", "Java, Systemdesign, Softwarearchitektur, TypeScript, NestJS, Express, Angular, Ionic, PostgreSQL, MongoDB"),
        ("KI-gestützte Entwicklung", "Claude Code, Cursor, GitHub Copilot, Projektregeln, eigene Skills, MCP-Server"),
    ],
    "de_general": [
        ("Sprachen und Plattformen", "Java, Dart, TypeScript, JavaScript, Flutter, Ionic, iOS, Android"),
        ("Architektur", "Systemdesign, Softwarearchitektur, API-Design"),
        ("Backend", "NestJS, Express, Serverpod, Relic, Shelf, Frog, REST-APIs, GraphQL"),
        ("Daten", "PostgreSQL, MongoDB, Redis, Firebase, lokale Speicherung, Offline-Synchronisation"),
        ("Engineering", "CI/CD, Git, GitHub, Authentifizierung, Echtzeitkommunikation, GetX, BLoC"),
        ("KI-gestützte Entwicklung", "Claude Code, Cursor, GitHub Copilot, Projektregeln, eigene Skills, MCP-Server"),
    ],
}

LANGS = {
    "en": [
        ("Arabic", "Native"),
        ("French", "Fluent"),
        ("English", "Full professional proficiency"),
        ("German", "Basic (A2)"),
    ],
    "de": [
        ("Arabisch", "Muttersprache"),
        ("Französisch", "Fließend"),
        ("Englisch", "Verhandlungssicher"),
        ("Deutsch", "Grundkenntnisse (A2)"),
    ],
}

LABELS = {
    "en_flutter": {
        "kind": "europass",
        "lang": "en",
        "doc_title": "Curriculum vitae — Iheb Meftah — Flutter Mobile Engineer",
        "cv_label": "Europass",
        "applied": "Job applied for",
        "profile": "Profile",
        "experience": "Work experience",
        "education": "Education and training",
        "projects": "Projects",
        "skills": "Digital skills",
        "languages": "Languages",
        "email": "Email",
        "phone": "Phone",
        "location": "Address",
        "location_value": "Germany",
    },
    "en_general": {
        "kind": "europass",
        "lang": "en",
        "doc_title": "Curriculum vitae — Iheb Meftah — Software Engineer",
        "cv_label": "Europass",
        "applied": "Job applied for",
        "profile": "Profile",
        "experience": "Work experience",
        "education": "Education and training",
        "projects": "Projects",
        "skills": "Digital skills",
        "languages": "Languages",
        "email": "Email",
        "phone": "Phone",
        "location": "Address",
        "location_value": "Germany",
    },
    "de_flutter": {
        "kind": "de",
        "lang": "de",
        "doc_title": "Lebenslauf — Iheb Meftah — Flutter-Entwickler",
        "cv_label": "Lebenslauf",
        "applied": "Zielposition",
        "profile": "Profil",
        "experience": "Berufserfahrung",
        "education": "Ausbildung",
        "projects": "Projekte",
        "skills": "Kenntnisse",
        "languages": "Sprachen",
        "email": "E-Mail",
        "phone": "Telefon",
        "location": "Wohnort",
        "location_value": "Deutschland",
    },
    "de_general": {
        "kind": "de",
        "lang": "de",
        "doc_title": "Lebenslauf — Iheb Meftah — Softwareentwickler",
        "cv_label": "Lebenslauf",
        "applied": "Zielposition",
        "profile": "Profil",
        "experience": "Berufserfahrung",
        "education": "Ausbildung",
        "projects": "Projekte",
        "skills": "Kenntnisse",
        "languages": "Sprachen",
        "email": "E-Mail",
        "phone": "Telefon",
        "location": "Wohnort",
        "location_value": "Deutschland",
    },
}

FILES = {
    "en_flutter": "Europass_Flutter_Mobile_Iheb_Meftah",
    "en_general": "Europass_Software_Engineer_Iheb_Meftah",
    "de_flutter": "Lebenslauf_Flutter_Mobil_DE_Iheb_Meftah",
    "de_general": "Lebenslauf_Software_Engineer_DE_Iheb_Meftah",
}


def pdf_styles():
    return {
        "kicker": ParagraphStyle(
            "kicker",
            fontName="Arial",
            fontSize=8,
            leading=9,
            textColor=BLUE,
            spaceAfter=0,
        ),
        "name": ParagraphStyle(
            "name",
            fontName="Arial-Bold",
            fontSize=16,
            leading=18,
            textColor=INK,
            spaceAfter=0,
        ),
        "role": ParagraphStyle(
            "role",
            fontName="Arial-Bold",
            fontSize=10,
            leading=12,
            textColor=BLUE,
            spaceBefore=0,
            spaceAfter=1,
        ),
        "contact": ParagraphStyle(
            "contact",
            fontName="Arial",
            fontSize=8,
            leading=10.2,
            textColor=INK,
        ),
        "section": ParagraphStyle(
            "section",
            fontName="Arial-Bold",
            fontSize=11,
            leading=13,
            textColor=BLUE,
            spaceBefore=0,
            spaceAfter=1,
        ),
        "body": ParagraphStyle(
            "body",
            fontName="Arial",
            fontSize=8.8,
            leading=10.6,
            textColor=INK,
            alignment=TA_LEFT,
        ),
        "job": ParagraphStyle(
            "job",
            fontName="Arial-Bold",
            fontSize=9.5,
            leading=11.5,
            textColor=INK,
        ),
        "meta": ParagraphStyle(
            "meta",
            fontName="Arial",
            fontSize=8.5,
            leading=10.5,
            textColor=MUTED,
        ),
        "dates": ParagraphStyle(
            "dates",
            fontName="Arial",
            fontSize=8.5,
            leading=10.5,
            textColor=INK,
            alignment=TA_RIGHT,
        ),
        "bullet": ParagraphStyle(
            "bullet",
            fontName="Arial",
            fontSize=9,
            leading=11.2,
            textColor=INK,
            leftIndent=8,
            bulletIndent=0,
            bulletFontName="Arial",
            bulletFontSize=8,
        ),
        "skill": ParagraphStyle(
            "skill",
            fontName="Arial",
            fontSize=8.8,
            leading=10.5,
            textColor=INK,
        ),
    }


def section_heading(text, styles):
    label = Paragraph(esc(text).upper(), styles["section"])
    rule = HRFlowable(width="100%", thickness=0.6, color=RULE, spaceBefore=0, spaceAfter=2)
    return KeepTogether([Spacer(1, 4), label, rule])


def job_block(job, styles):
    left = Paragraph(esc(job["title"]), styles["job"])
    right = Paragraph(esc(job["dates"]), styles["dates"])
    head = Table([[left, right]], colWidths=[132 * mm, 46 * mm])
    head.setStyle(
        TableStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]
        )
    )
    org = Paragraph(esc(job["org"]), styles["meta"])
    body = Paragraph(esc(job["text"]), styles["body"])
    return KeepTogether([Spacer(1, 3), head, org, Spacer(1, 1), body])


PLAIN_CELLS = [
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ("TOPPADDING", (0, 0), (-1, -1), 1),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 1.2),
]


def project_row(name, detail, tech, url, styles):
    """Name, description and right-aligned technologies on a single line."""
    tech_width = pdfmetrics.stringWidth(tech, "Arial", styles["dates"].fontSize) + 2
    name_width = PROJECT_NAME_MM * mm
    row = Table(
        [[
            Paragraph(f"<a href='{url}' color='#0B3A82'><b>{esc(name)}</b></a>", styles["body"]),
            Paragraph(esc(detail), styles["body"]),
            Paragraph(f"<font color='#3F3F3F'>{esc(tech)}</font>", styles["dates"]),
        ]],
        colWidths=[name_width, 178 * mm - name_width - tech_width, tech_width],
    )
    row.setStyle(TableStyle(PLAIN_CELLS))
    return row


def language_table(langs, styles):
    """One column per language: name above, level below."""
    table = Table(
        [
            [Paragraph(f"<b>{esc(n)}</b>", styles["body"]) for n, _ in langs],
            [Paragraph(esc(level), styles["meta"]) for _, level in langs],
        ],
        colWidths=[178 * mm / len(langs)] * len(langs),
    )
    table.setStyle(TableStyle(PLAIN_CELLS))
    return table


def build_pdf(key: str):
    labels = LABELS[key]
    styles = pdf_styles()
    path = ROOT / f"{FILES[key]}.pdf"
    doc = BaseDocTemplate(
        str(path),
        pagesize=A4,
        title=labels["doc_title"],
        author="Iheb Meftah",
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=11 * mm,
        bottomMargin=11 * mm,
    )
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="main", showBoundary=0)

    def on_page(canvas, document):
        canvas.saveState()
        canvas.setFillColor(BLUE)
        canvas.rect(0, A4[1] - 3.2 * mm, A4[0], 3.2 * mm, fill=1, stroke=0)
        canvas.setFillColor(MUTED)
        canvas.setFont("Arial", 8)
        canvas.drawString(14 * mm, 5.5 * mm, "Iheb Meftah")
        canvas.drawRightString(A4[0] - 14 * mm, 5.5 * mm, str(document.page))
        canvas.restoreState()

    doc.addPageTemplates([PageTemplate(id="main", frames=[frame], onPage=on_page)])

    photo = Image(str(PHOTO), width=26 * mm, height=26 * mm, kind="proportional")
    left = [
        Paragraph(esc(labels["cv_label"]).upper(), styles["kicker"]),
        Paragraph("Iheb Meftah", styles["name"]),
        Paragraph(esc(ROLES[key]), styles["role"]),
    ]
    email_phone = Paragraph(
        f"<b>{esc(labels['email'])}:</b> <a href='mailto:{EMAIL}' color='#0B3A82'>{esc(EMAIL)}</a>"
        f"&nbsp;&nbsp;&nbsp;<b>{esc(labels['phone'])}:</b> {esc(PHONE)}",
        styles["contact"],
    )
    links = Paragraph(
        f"<b>LinkedIn:</b> <a href='{LINKEDIN}' color='#0B3A82'>linkedin.com/in/ihebmeftah666</a>"
        f"&nbsp;&nbsp;<b>GitHub:</b> <a href='{GITHUB}' color='#0B3A82'>github.com/ihebmeftah</a>"
        f"&nbsp;&nbsp;<b>Portfolio:</b> <a href='{PORTFOLIO}' color='#0B3A82'>ihebportfolio.web.app</a>",
        styles["contact"],
    )
    left += [Spacer(1, 6), email_phone, links]
    header = Table([[left, photo]], colWidths=[148 * mm, 30 * mm])
    header.setStyle(
        TableStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (1, 0), (1, 0), "RIGHT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]
        )
    )

    story = [header]
    story.append(section_heading(labels["profile"], styles))
    story.append(Paragraph(esc(PROFILES[key]), styles["body"]))
    story.append(section_heading(labels["experience"], styles))
    for job in JOBS[key]:
        story.append(job_block(job, styles))

    edu_title, edu_org, edu_dates = EDU["de" if labels["lang"] == "de" else "en"]
    story.append(section_heading(labels["education"], styles))
    edu_head = Table(
        [[Paragraph(esc(edu_title), styles["job"]), Paragraph(esc(edu_dates), styles["dates"])]],
        colWidths=[132 * mm, 46 * mm],
    )
    edu_head.setStyle(
        TableStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]
        )
    )
    story.append(Spacer(1, 4))
    story.append(edu_head)
    story.append(Paragraph(esc(edu_org), styles["meta"]))

    story.append(section_heading(labels["projects"], styles))
    for name, detail, tech, url in PROJECTS[key]:
        story.append(project_row(name, detail, tech, url, styles))

    story.append(section_heading(labels["skills"], styles))
    for i, (group, items) in enumerate(SKILLS[key]):
        story.append(Paragraph(f"<b>{esc(group)}:</b> {esc(items)}", styles["skill"]))
        if i < len(SKILLS[key]) - 1:
            story.append(Spacer(1, 1.5))

    story.append(section_heading(labels["languages"], styles))
    story.append(Spacer(1, 1))
    story.append(language_table(LANGS[labels["lang"]], styles))

    doc.build(story)
    return path


def set_run_font(run, name="Calibri", size=11, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_hyperlink(paragraph, text, url, size=11, bold=False):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0B3A82")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    r_pr.append(sz)
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    if bold:
        b = OxmlElement("w:b")
        r_pr.append(b)
    new_run.append(r_pr)
    text_elem = OxmlElement("w:t")
    text_elem.text = text
    new_run.append(text_elem)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def shade_paragraph(paragraph):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "0B3A82")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def set_doc_language(doc, lang):
    styles = doc.styles
    for style_name in ("Normal", "Heading 1", "Title"):
        style = styles[style_name]
        r_pr = style.element.get_or_add_rPr()
        lang_el = r_pr.find(qn("w:lang"))
        if lang_el is None:
            lang_el = OxmlElement("w:lang")
            r_pr.append(lang_el)
        lang_el.set(qn("w:val"), lang)
        lang_el.set(qn("w:eastAsia"), lang)


def add_text(paragraph, text, size=11, bold=False, color=None, font="Calibri"):
    run = paragraph.add_run(text)
    set_run_font(run, font, size, bold, color)
    return run


def tighten(paragraph, before=0, after=2, line=1.05):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE


def build_docx(key: str):
    labels = LABELS[key]
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Cm(1.6)
    section.right_margin = Cm(1.6)
    section.top_margin = Cm(1.4)
    section.bottom_margin = Cm(1.4)
    lang = "de-DE" if labels["lang"] == "de" else "en-US"
    set_doc_language(doc, lang)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(0x1C, 0x1C, 0x1C)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

    heading = doc.styles["Heading 1"]
    heading.font.name = "Calibri"
    heading.font.size = Pt(13)
    heading.font.bold = True
    heading.font.color.rgb = RGBColor(0x0B, 0x3A, 0x82)
    heading._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    heading.paragraph_format.space_before = Pt(12)
    heading.paragraph_format.space_after = Pt(4)

    core = doc.core_properties
    core.author = "Iheb Meftah"
    core.title = labels["doc_title"]
    core.subject = labels["doc_title"]
    core.category = "CV"
    core.language = lang

    kicker = doc.add_paragraph()
    tighten(kicker, 0, 0)
    add_text(kicker, labels["cv_label"].upper(), 9, True, (0x0B, 0x3A, 0x82))

    name = doc.add_paragraph()
    tighten(name, 0, 0)
    add_text(name, "Iheb Meftah", 22, True, (0x1C, 0x1C, 0x1C))

    role = doc.add_paragraph()
    tighten(role, 0, 4)
    add_text(role, ROLES[key], 13, True, (0x0B, 0x3A, 0x82))

    try:
        pic = doc.add_paragraph()
        tighten(pic, 0, 4)
        run = pic.add_run()
        run.add_picture(str(PHOTO), width=Cm(2.6))
    except Exception:
        pass

    def labeled(label, value, url=None):
        p = doc.add_paragraph()
        tighten(p, 0, 0, 1.0)
        add_text(p, f"{label}: ", 11, True)
        if url:
            add_hyperlink(p, value, url, 11)
        else:
            add_text(p, value, 11)

    contact = doc.add_paragraph()
    tighten(contact, 0, 0, 1.0)
    add_text(contact, f"{labels['email']}: ", 11, True)
    add_hyperlink(contact, EMAIL, f"mailto:{EMAIL}", 11)
    add_text(contact, "    ", 11)
    add_text(contact, f"{labels['phone']}: ", 11, True)
    add_text(contact, PHONE, 11)

    links = doc.add_paragraph()
    tighten(links, 0, 2, 1.0)
    add_text(links, "LinkedIn: ", 11, True)
    add_hyperlink(links, "linkedin.com/in/ihebmeftah666", LINKEDIN, 11)
    add_text(links, "    ", 11)
    add_text(links, "GitHub: ", 11, True)
    add_hyperlink(links, "github.com/ihebmeftah", GITHUB, 11)
    add_text(links, "    ", 11)
    add_text(links, "Portfolio: ", 11, True)
    add_hyperlink(links, "ihebportfolio.web.app", PORTFOLIO, 11)

    def h1(text):
        p = doc.add_heading(text, level=1)
        shade_paragraph(p)
        return p

    h1(labels["profile"])
    p = doc.add_paragraph()
    tighten(p, 0, 2, 1.08)
    add_text(p, PROFILES[key], 11)

    h1(labels["experience"])
    for job in JOBS[key]:
        p = doc.add_paragraph()
        tighten(p, 8, 0)
        add_text(p, job["title"], 12, True)
        add_text(p, "  |  ", 12)
        add_text(p, job["dates"], 11)
        p = doc.add_paragraph()
        tighten(p, 0, 1)
        add_text(p, job["org"], 11, False, (0x3F, 0x3F, 0x3F))
        bp = doc.add_paragraph()
        tighten(bp, 1, 2, 1.05)
        add_text(bp, job["text"], 11)

    edu_title, edu_org, edu_dates = EDU["de" if labels["lang"] == "de" else "en"]
    h1(labels["education"])
    p = doc.add_paragraph()
    tighten(p, 2, 0)
    add_text(p, edu_title, 12, True)
    add_text(p, "  |  ", 12)
    add_text(p, edu_dates, 11)
    p = doc.add_paragraph()
    tighten(p, 0, 2)
    add_text(p, edu_org, 11, False, (0x3F, 0x3F, 0x3F))

    h1(labels["projects"])
    for name, detail, tech, url in PROJECTS[key]:
        p = doc.add_paragraph()
        tighten(p, 1, 2, 1.05)
        stops = p.paragraph_format.tab_stops
        stops.add_tab_stop(Mm(PROJECT_NAME_MM))
        stops.add_tab_stop(Mm(178), WD_TAB_ALIGNMENT.RIGHT)
        add_hyperlink(p, name, url, 10, bold=True)
        add_text(p, f"\t{detail}", 10)
        add_text(p, f"\t{tech}", 10, False, (0x3F, 0x3F, 0x3F))

    h1(labels["skills"])
    for group, items in SKILLS[key]:
        p = doc.add_paragraph()
        tighten(p, 1, 1, 1.05)
        add_text(p, f"{group}: ", 11, True)
        add_text(p, items, 11)

    h1(labels["languages"])
    langs = LANGS[labels["lang"]]
    for row in (0, 1):
        p = doc.add_paragraph()
        tighten(p, 0, 0)
        for i, lang_entry in enumerate(langs):
            if i:
                p.paragraph_format.tab_stops.add_tab_stop(Mm(178 * i / len(langs)))
                add_text(p, "\t", 10)
            add_text(p, lang_entry[row], 10, row == 0, None if row == 0 else (0x3F, 0x3F, 0x3F))

    path = ROOT / f"{FILES[key]}.docx"
    doc.save(path)
    return path


def main():
    for key in FILES:
        pdf = build_pdf(key)
        docx = build_docx(key)
        print(pdf.name)
        print(docx.name)


if __name__ == "__main__":
    main()
