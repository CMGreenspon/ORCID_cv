"""Build my CV (or a papers-only list) from an ORCID export.

Usage:
    python my_cv.py              # uses MODE below
    python my_cv.py --mode cv
    python my_cv.py --mode papers
    python my_cv.py --style greenspon-condensed
    python my_cv.py --split      # selected and other publications as two sections
"""

import argparse
import os
import sys

import orcid_cv as ocv

# %% Settings
MODE = "cv"  # "cv" for the whole CV, "papers" for publications only

ORCID_DIR = r"C:\Users\cmgreenspon\Downloads\0000-0002-6806-3302"
STYLE = "greenspon-condensed"
BACKEND = "reportlab"  # or "typst"
SPLIT_PUBS = True  # True to list STARRED_WORKS in their own section, others after
OUTPUT_FNAMES = {
    "cv": r"C:\Users\cmgreenspon\OneDrive - The University of Chicago\Miscellaneous\CMG_CV.pdf",
    "papers": r"C:\Users\cmgreenspon\Downloads\CMG_Papers.pdf",
}

# Works with co-first/last authors: work ID -> (num_first, num_last)
EQUAL_AUTHORS = {
    "104077035": (2, 0), # Cuneate
    "117624833": (2, 0), # S2 texture
    "146346630": (3, 0), # Nat comms ICMS connectivity
    "217401609": (0, 2), # Breast psychophysics
    "184953056": (0, 2), # Valle Science
    "220811378": (2, 1), # ICMS Safety
}

# Selected works: their own section when splitting publications, otherwise marked
# with a star in the papers-only list
STARRED_WORKS = [
    "220811378", # ICMS Safety
    "104077035", # Cuneate
    "173243281", # NBME 24
    "184953056", # Valle Science
    "50152425", # Spinal lamina
]


def get_work(orcid_dict, work_id):
    """Return a work by ID, or None (with a warning) if it isn't in the export."""
    work = orcid_dict["work"].get(work_id)
    if work is None:
        print(f"Warning: work {work_id} not found in ORCID export; skipping.")
    return work


def load_orcid(orcid_dir):
    if not os.path.isdir(orcid_dir):
        sys.exit(
            f"Error: ORCID source folder not found: {orcid_dir}\n"
            "Download your ORCID export and set ORCID_DIR (or pass --orcid-dir)."
        )
    orcid_dict = ocv.extract_orcid_info(orcid_dir)

    # Add co-first/last authors
    for work_id, (num_first, num_last) in EQUAL_AUTHORS.items():
        work = get_work(orcid_dict, work_id)
        if work is not None:
            ocv.add_equal_author(work["authors"], num_first, num_last)

    # Add pending applications
    # orcid_dict["funding"]["123456"] = {
    #     "title": "Reshaping encoding and decoding algorithms for bidirectional brain-computer interfaces",
    #     "role": "CoI",
    #     "org": "National Institutes of Health",
    #     "id": "R01 (Pending)",
    #     "start_year": "2025",
    #     "end_year": "",
    #     "value": "",
    # }

    # Add reviews that don't get added to ORCID
    orcid_dict["reviews"]["1"] = {"org": "Cerebral Cortex"}

    # Replace some names
    for k, v in orcid_dict["reviews"].items():
        if "Proceedings Of The National Academy Of Sciences" in v["org"]:
            v["org"] = "PNAS"

    return orcid_dict


def add_publication_sections(elements, orcid_dict, config, split):
    """Add publications as one section, or as selected and other sections."""
    pub_types = ["journal-article", "preprint"]
    if not split:
        ocv.add_work_section(elements, orcid_dict, config, "Research Publications", pub_types)
        return

    for work_id in STARRED_WORKS:
        get_work(orcid_dict, work_id)  # warn about IDs missing from the export
    ocv.add_work_section(
        elements, orcid_dict, config, "Selected Publications", pub_types, only=STARRED_WORKS
    )
    ocv.add_work_section(
        elements, orcid_dict, config, "Other Publications", pub_types, exclude=STARRED_WORKS
    )


def add_cv_sections(elements, orcid_dict, config, split):
    ocv.add_person_section(elements, orcid_dict, config)
    ocv.add_affiliation_section(elements, orcid_dict, config, "Employment", "employment")
    ocv.add_affiliation_section(elements, orcid_dict, config, "Education", "education")
    add_publication_sections(elements, orcid_dict, config, split)
    ocv.add_work_section(
        elements, orcid_dict, config, "Conference Presentations", ["conference-presentation"]
    )
    ocv.add_work_section(elements, orcid_dict, config, "Invited Talks", "public-speech")
    ocv.add_funding_section(elements, orcid_dict, config, "Funding")
    ocv.add_service_section(elements, orcid_dict, config, "Mentorship", match="Advisor")
    ocv.add_service_section(elements, orcid_dict, config, "Service", exclude="Advisor")
    ocv.add_review_section(elements, orcid_dict, config, "Peer Review")
    ocv.add_work_section(elements, orcid_dict, config, "Book Chapters", "book-chapter")
    # ocv.add_work_section(elements, orcid_dict, config, "Software", "software")


def add_papers_sections(elements, orcid_dict, config, split):
    # Add stars to some titles, unless they are getting a section of their own
    if not split:
        for work_id in STARRED_WORKS:
            work = get_work(orcid_dict, work_id)
            if work is not None and not work["title"].startswith("*"):
                work["title"] = "*" + work["title"]

    add_publication_sections(elements, orcid_dict, config, split)


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "--mode",
        choices=["cv", "papers"],
        default=MODE,
        help=f"whole CV or publications only (default: {MODE})",
    )
    parser.add_argument("--output", help="output PDF path (overrides the default for the mode)")
    parser.add_argument(
        "--orcid-dir", default=ORCID_DIR, help="ORCID export folder (default: ORCID_DIR)"
    )
    parser.add_argument(
        "--style",
        default=STYLE,
        help=f"CV style, e.g. greenspon-default, greenspon-condensed or academic-serif (default: {STYLE})",
    )
    parser.add_argument(
        "--split",
        action=argparse.BooleanOptionalAction,
        default=SPLIT_PUBS,
        help=f"split publications into selected and other sections (default: {SPLIT_PUBS})",
    )
    args = parser.parse_args()

    orcid_dict = load_orcid(args.orcid_dir)
    config = ocv.make_document_config(args.style, backend=BACKEND)
    config["page_footer"] = True

    elements = []
    if args.mode == "cv":
        add_cv_sections(elements, orcid_dict, config, args.split)
    else:
        add_papers_sections(elements, orcid_dict, config, args.split)

    output_fname = args.output or OUTPUT_FNAMES[args.mode]
    fullname = orcid_dict["personal"]["fullname"]
    ocv.build_document(
        output_fname, elements, config, title=fullname + " - CV", author=fullname
    )
    print(f"Saved {os.path.abspath(output_fname)}")


if __name__ == "__main__":
    main()
