Resources directory

Use this folder to store your PPT/PPTX templates and other static assets for this project.

Notes for Forge apps:
- Files here are committed to source control but are NOT served statically by Forge at runtime.
- If you need to use a template at runtime, typical options are:
  1) Bundle a small asset via import in code (best for small files),
  2) Host the file externally (add egress in manifest) and fetch it from the frontend/resolver,
  3) Store/retrieve the file via Forge storage from a resolver.

Place your template file(s) in this folder, e.g. resources/template.pptx

