# apjansing.github.io

My resume, as a website and as downloadable files, from one source.

- **Content:** [`_data/resume.yml`](_data/resume.yml). Edit only this.
- **Website:** GitHub Pages builds the site from `master` with Jekyll; it shows the `base` variant.
- **PDF / DOCX / TXT:** `uv run resume/ats/build.py` writes every variant to `resume/ats/out/`. Commit the results; the site's download buttons point at them.

## Variants

Any job, bullet, project or section in `resume.yml` can carry `only: [variant]` or `skip: [variant]`.
`base` has no military section; `veteran` adds it.

## Local preview

```bash
docker run --rm -it -p 4000:4000 -v "$PWD":/srv -v jekyll-bundle:/usr/local/bundle -w /srv \
  ruby:3.3 bash -c "bundle install && bundle exec jekyll serve --host 0.0.0.0"
```

The old LaTeX resumes stay in `resume/` as an archive.
