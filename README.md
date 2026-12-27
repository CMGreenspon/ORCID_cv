# ORCID_cv
Pipeline for creating a CV from the ORCID xml dump file.\
To download your own xml dump file login to your ORCID account then:\
User -> Account Settings -> "Download your ORCID data"\
Follow the 'Quick build' example in ```examples.py```:
```python
import orcid_cv as ocv
orcid_dir = r"C:\Users\somlab\Downloads\0000-0002-6806-3302"
output_fname = r"C:\Users\somlab\Downloads\quick_build_output_example.pdf"
ocv.quick_build(orcid_dir, output_fname)
```
This will generate something like [this example pdf](quick_build_output_example.pdf).

## Choosing a PDF engine
The same parsed ORCID data can be typeset by either of two backends:

| backend | engine | notes |
| --- | --- | --- |
| `reportlab` (default) | [reportlab](https://pypi.org/project/reportlab/) | flowables and tables, drawn directly |
| `typst` | [typst](https://pypi.org/project/typst/) | generates Typst markup and compiles it; the pip package bundles the compiler, so nothing extra to install |

Pass `backend` to `quick_build`:
```python
ocv.quick_build(orcid_dir, output_fname, backend='typst')
```
or to `make_document_config` when assembling a CV section by section. Every
`add_*_section` call and `build_document` dispatch on the config, so only that one
line changes:
```python
config = ocv.make_document_config('greenspon-default', backend='typst')
config['page_footer'] = True  # 'Page X of Y' + today's date in the footer
elements = []
ocv.add_person_section(elements, orcid_dict, config)
ocv.add_affiliation_section(elements, orcid_dict, config, 'Employment', 'employment')
ocv.add_work_section(elements, orcid_dict, config, 'Research Publications', 'journal-article')
ocv.add_service_section(elements, orcid_dict, config, 'Mentorship & Service')
ocv.build_document(output_fname, elements, config, title='My CV')
```

## Mentorship and service
`add_service_section` renders the records ORCID keeps under
`affiliations/services`. ORCID stores mentorship and other service in that one
folder with no field distinguishing them, so pass `match` or `exclude` to split
them across two CV sections by a case-insensitive substring of the role title:
```python
ocv.add_service_section(elements, orcid_dict, config, 'Mentorship', match='Advisor')
ocv.add_service_section(elements, orcid_dict, config, 'Service', exclude='Advisor')
```
Both accept a single string or a list of strings. With neither argument every
service record is listed under one heading.

If you already have an `ORCID.json` cache from an earlier version, the service
section is read back out of the XML and added to it on the next load — no need
to delete the cache.
The two engines produce very similar, not identical, output: typst typesets a little
more compactly and handles unusual characters in titles more gracefully, while
reportlab strips anything that looks like an HTML tag.

To keep the generated Typst markup (to tweak it by hand or compile it yourself),
pass `save_source`:
```python
ocv.build_document(output_fname, elements, config, save_source=r"cv.typ")
```

## Selected and other publications
`add_work_section` takes `only` and `exclude` lists of work IDs (ORCID put-codes;
`ocv.list_works(orcid_dir)` prints them), so one list splits a work type in two:
```python
selected = ["104077035", "169596753"]
pubs = ["journal-article", "preprint"]
ocv.add_work_section(elements, orcid_dict, config, 'Selected Publications', pubs, only=selected)
ocv.add_work_section(elements, orcid_dict, config, 'Other Publications', pubs, exclude=selected)
```
In `my_cv.py`, set `SPLIT_PUBS = True` or pass `--split` to do this with `STARRED_WORKS`.

## Layout of the package
* `parser.py` – reads the ORCID XML dump into a dictionary (cached as `ORCID.json`);
  employments, educations and services all share one affiliation loader
* `content.py` – turns that dictionary into markup-free entries shared by both backends
* `builder.py` / `styles.py` – reportlab document assembly and styling
* `typst_builder.py` / `typst_styles.py` – the same, emitting Typst markup
* `config.py` – per-style, per-backend settings (fonts, sizes, spacing)

## Environment
```bash
conda env create -f environment.yml
conda activate orcid_cv
```
