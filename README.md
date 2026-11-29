# apjansing.github.io

My resume as a website and as downloadable files, all assembled from one library of small pieces.

```
resume/
  content/     one Markdown file per item: a bullet, a skill group, a degree...
  configs/     which items go in which sections, in what order
  views/       generated Obsidian notes that embed each config's items (preview; not committed)
  out/         generated DOCX / PDF / TXT (not committed)
  build.py     uv run resume/build.py
```

## Editing

Change a bullet by editing its file under `resume/content/` and push to `master`. The
[Pages workflow](.github/workflows/pages.yml) runs `resume/build.py`, builds the site with Jekyll and
deploys it, download files included. Pull requests run the same build without deploying.

Run `uv run resume/build.py` locally to get the files in `out/`, refresh the Obsidian views, and
regenerate `_data/resume.yml` (what the website renders). None of those are committed.

- A file's leading `NN-` sets its order and isn't part of its id: `skills/30-cloud-and-devops.md` is
  `skills/cloud-and-devops`. `uv run resume/build.py --list` prints every id.
- A folder holding `_entry.md` is one job or project; `_entry.md` holds its title, company or link,
  location, dates and `start` (unnumbered entry folders sort newest `start` first).
- Front matter holds metadata (skill `label`, degree fields). Obsidian `%%comments%%` are stripped, so
  you can leave evidence notes next to a bullet.

## Configs

```yaml
# configs/base.yml
output: Alexander_Jansing        # out/Alexander_Jansing.{docx,pdf,txt}
sections:
  - heading: Skills
    include: skills/             # a folder: everything in it, in order
  - heading: Experience
    include: [experience/horizon-next, experience/tetrascience/instrument-parsers]   # or single items
    exclude: experience/horizon-next/delivery-volume                                 # per section
exclude:                         # anywhere in this resume
  - skills/cloud-and-devops
```

`extends: base` starts from another config. The child's `exclude` adds to the parent's, `add_sections`
appends sections, `sections` replaces them, and `contact:` overrides fields such as `headline`.
`jekyll: true` writes the website's data instead of files (see `configs/web.yml`).

## Local preview

Run `uv run resume/build.py` first (the site renders the generated `_data/resume.yml`), then:

```bash
docker run --rm -it -p 4000:4000 -v "$PWD":/srv -v jekyll-bundle:/usr/local/bundle -w /srv \
  ruby:3.3 bash -c "bundle install && bundle exec jekyll serve --host 0.0.0.0"
```

The old LaTeX resumes stay in `resume/` as an archive.
