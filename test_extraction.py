import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import vet_scraper as v

TEAM = """<html><body>
<div><h3>Jane Q. Smith, DVM</h3><p>Medical Director</p><a href="mailto:jane@clinic.test">Email</a><a href="tel:+16145550111">Call</a></div>
<div><h3>Dr. Raj Patel</h3><p>Associate Veterinarian</p></div>
<div><h3>Maria Lopez, CVT</h3><p>Veterinary Technician</p></div>
<div><h3>Tom Becker</h3><p>Practice Manager</p></div>
<div><h3>Our Services</h3><p>Dental Care Assistant Programs</p></div>
</body></html>"""

def names(people): return {p["name"] for p in people}

def test_veterinarians_only_by_default():
    got = v.extract_people(TEAM, ["veterinarian"])
    assert names(got) == {"Jane Q. Smith", "Raj Patel"}

def test_other_positions():
    got = v.extract_people(TEAM, ["technician", "manager"])
    assert names(got) == {"Maria Lopez", "Tom Becker"}

def test_individual_contact_is_attached():
    jane = next(p for p in v.extract_people(TEAM, ["veterinarian"]) if p["name"].startswith("Jane"))
    assert jane["email"] == "jane@clinic.test" and jane["phone"] == "(614) 555-0111"

def test_site_headings_are_not_people():
    assert "Our Services" not in names(v.extract_people(TEAM, ["veterinarian", "technician", "manager", "assistant"]))

def test_classify():
    assert v.classify("Veterinary Technician") == "technician"
    assert v.classify("Practice Manager") == "manager"
    assert v.classify("Associate Veterinarian") == "veterinarian"

def test_filters():
    F = v.compile_filters(dict(states=["Ohio"], positions=["vets"], hospitals=["All Pets"]))
    assert F["states"] == ["OH"] and F["positions"] == ["veterinarian"]
    assert v.location_ok(F, {"state": "OH", "city": "Columbus"}) is True
    assert v.location_ok(F, {"state": "AZ", "city": "Tucson"}) is False
    assert v.location_ok(F, {}) is None
    assert v.hospital_ok(F, "All Pets Veterinary Hospital", "allpetsvetnh.com")

def test_location_from_footer():
    from bs4 import BeautifulSoup
    soup = BeautifulSoup("<footer>123 Main St, Columbus, OH 43004</footer>", "lxml")
    assert v.loc_str(v.find_location(soup)) == "Columbus, OH"

def test_hospital_contact_only_strips_personal_contact():
    state = {"x": dict(domain="a.test", group="NVA", status="ok", hospital="A", city="Columbus", state="OH",
                       location="Columbus, OH", site_email="info@a.test", site_phone="(614) 555-0100",
                       people=[dict(name="Jane Smith", position="Vet", category="veterinarian",
                                    email="jane@a.test", phone="(614) 555-0111", source_url="http://a.test/team")])}
    F = v.compile_filters(dict())
    row = v.build_rows(state, F, hospital_only=True)[0][0]
    assert row["Email Address"] == "info@a.test" and row["Phone Number"] == "(614) 555-0100"
    assert row["Contact Type"] == "Hospital general"
