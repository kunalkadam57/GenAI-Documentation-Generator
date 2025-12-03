# app.py
import streamlit as st
import json
import time
import uuid
import requests
from datetime import datetime
from io import BytesIO
import markdown2
from docx import Document

# ---------- CONFIG ----------
# If you have a backend, set BACKEND_BASE in Streamlit secrets or env and enable backend calls.
BACKEND_BASE = st.secrets.get("BACKEND_BASE", "")  # e.g., "http://localhost:8000"
USE_BACKEND = bool(BACKEND_BASE)

# ---------- HELPERS ----------
def detect_platform(obj):
    """Heuristic platform detection for uploaded pipeline JSON."""
    if isinstance(obj, dict):
        # ADF typical: 'properties' with 'activities'
        if "properties" in obj and isinstance(obj["properties"], dict) and "activities" in obj["properties"]:
            return "ADF"
        # Synapse pipeline JSONs often similar, may contain 'activities' at top-level
        if "activities" in obj:
            return "Synapse"
        # Fabric may have 'pipelines' or 'items' keys
        if "pipelines" in obj or "items" in obj:
            return "Fabric"
    return "Generic"

def validate_json_for_platform(obj, platform):
    """Return (valid:bool, errors:list, normalized:dict)"""
    errors = []
    normalized = obj
    if platform == "ADF":
        if "properties" not in obj or "activities" not in obj["properties"]:
            errors.append("ADF JSON must contain properties.activities")
    elif platform == "Synapse":
        if "activities" not in obj:
            errors.append("Synapse pipeline JSON should contain activities")
    elif platform == "Fabric":
        if not ("pipelines" in obj or "items" in obj):
            errors.append("Fabric JSON should contain pipelines or items")
    else:
        # Generic checks
        if not isinstance(obj, dict):
            errors.append("Uploaded file is not a valid JSON object")
    return (len(errors) == 0, errors, normalized)

def human_pipeline_name(obj, platform):
    try:
        if platform == "ADF":
            return obj.get("name") or obj.get("properties", {}).get("annotations", [{}])[0].get("name") or "ADF_Pipeline"
        return obj.get("name") or obj.get("id") or "pipeline"
    except Exception:
        return "pipeline"

def call_backend_validate(payload, platform, filename):
    url = f"{BACKEND_BASE}/api/validate"
    r = requests.post(url, json={"platform": platform, "fileName": filename, "payload": payload}, timeout=30)
    r.raise_for_status()
    return r.json()

def call_backend_generate(normalized_json, platform, pipeline_name, doc_type, out_format):
    url = f"{BACKEND_BASE}/api/generate"
    body = {
        "platform": platform,
        "pipelineName": pipeline_name,
        "normalizedJson": normalized_json,
        "docType": doc_type,
        "outputFormat": out_format
    }
    r = requests.post(url, json=body, timeout=60)
    r.raise_for_status()
    return r.json()  # expects {"status":"started","jobId":...}

def call_backend_result(job_id):
    url = f"{BACKEND_BASE}/api/result/{job_id}"
    r = requests.get(url, timeout=30)
    r.raise_for_status()
    return r.json()

def simple_local_generate_markdown(normalized_json, platform, pipeline_name, doc_type):
    """Fallback generator if backend not available — creates a simple markdown doc."""
    generated_on = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")
    md = [f"# {pipeline_name} ({platform})", f"_Generated on {generated_on}_", ""]
    # Purpose
    md.append("## Purpose")
    md.append(f"Auto-generated documentation for pipeline **{pipeline_name}**.")
    md.append("")
    # Activities summary (ADF-style)
    activities = None
    if platform == "ADF":
        activities = normalized_json.get("properties", {}).get("activities", [])
    elif platform == "Synapse":
        activities = normalized_json.get("activities", [])
    elif platform == "Fabric":
        activities = normalized_json.get("pipelines") or normalized_json.get("items")
    else:
        # try common places
        activities = normalized_json.get("activities") or normalized_json.get("tasks") or []
    md.append("## Activities")
    if activities:
        for idx, a in enumerate(activities[:200], start=1):
            name = a.get("name", a.get("id", f"activity_{idx}"))
            a_type = a.get("type") or a.get("activityType") or "Unknown"
            md.append(f"**{idx}. {name}** — Type: `{a_type}`")
            # small snippet if available
            props = a.get("typeProperties") or a.get("properties") or {}
            if isinstance(props, dict) and "source" in props:
                md.append(f"- Source: `{props.get('source')}`")
            md.append("")
    else:
        md.append("_No activities detected in JSON or activities list empty._")
    # Sources & sinks quick scan
    md.append("## Quick Scan: Sources & Sinks (heuristic)")
    sources = []
    sinks = []
    def collect_io(a):
        tp = a.get("typeProperties", {}) if isinstance(a, dict) else {}
        if isinstance(tp, dict):
            for k in ["source", "sink", "dataset", "linkedServiceName", "connection"]:
                if k in tp:
                    if "source" in k or "dataset" in k:
                        sources.append(str(tp[k]))
                    else:
                        sinks.append(str(tp[k]))
    for a in activities or []:
        collect_io(a)
    if sources:
        md.append("- Sources:")
        for s in set(sources) :
            md.append(f"  - `{s}`")
    if sinks:
        md.append("- Sinks:")
        for s in set(sinks):
            md.append(f"  - `{s}`")
    # Footer
    md.append("---")
    md.append("_This doc was auto-generated by MetaMinds (POC). Verify content before publishing._")
    return "\n".join(md)

def markdown_to_docx(md_text):
    """Very simple converter from markdown to a DOCX file object (BytesIO)."""
    html = markdown2.markdown(md_text)
    # Very simple: strip tags crudely — for POC use python-docx to create paragraphs
    doc = Document()
    lines = md_text.splitlines()
    for line in lines:
        if line.startswith("# "):
            doc.add_heading(line[2:].strip(), level=1)
        elif line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=2)
        elif line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=3)
        else:
            doc.add_paragraph(line)
    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

# ---------- STREAMLIT UI ---------------------------------------------------------------------------------
st.set_page_config(page_title="MetaMinds — DocGen (POC)", layout="wide")
st.header("MetaMinds — AI Pipeline Documentation (POC)")

# Sidebar: settings & quick info
with st.sidebar:
    st.subheader("Upload & Generate")
    st.markdown("Upload pipeline JSON files exported from **ADF / Synapse / Fabric**.")
    st.write("Backend:", "Connected" if USE_BACKEND else "Not connected (local fallback)")

# Main upload area
st.subheader("1) Upload pipeline JSON(s)")
uploaded_files = st.file_uploader("Choose one or more JSON files", type=["json"], accept_multiple_files=True)

col1, col2 = st.columns([2,1])
with col1:
    platform = st.selectbox("Platform (or let detect)", ["Auto-detect", "ADF", "Synapse", "Fabric", "Generic"])
    doc_type = st.selectbox("Document type", ["Pipeline Summary", "Activity Breakdown", "Lineage Report"])
    out_format = st.radio("Output format", ["Markdown", "DOCX"])
    redact = st.checkbox("Redact potential secrets (basic)", value=True)
with col2:
    validate_btn = st.button("Validate")
    generate_btn = st.button("Generate Docs")

# Job list in session_state
if "jobs" not in st.session_state:
    st.session_state.jobs = {}

# Validation logic
validated_items = []
if validate_btn and uploaded_files:
    for f in uploaded_files:
        try:
            raw = f.read().decode("utf-8")
            obj = json.loads(raw)
            detected = detect_platform(obj) if platform == "Auto-detect" else platform
            valid, errors, normalized = validate_json_for_platform(obj, detected)
            item = {
                "filename": f.name,
                "platform": detected,
                "valid": valid,
                "errors": errors,
                "normalized": normalized
            }
            validated_items.append(item)
        except Exception as e:
            validated_items.append({"filename": getattr(f, "name", "unknown"), "platform": "Unknown", "valid": False, "errors": [str(e)], "normalized": None})
    st.success(f"Validated {len(validated_items)} file(s). Scroll below for results.")

# Show validation results
if validated_items:
    st.subheader("Validation results")
    for it in validated_items:
        st.markdown(f"**{it['filename']}** — Platform: **{it['platform']}** — Valid: **{it['valid']}**")
        if it["errors"]:
            st.error("\n".join(it["errors"]))
        else:
            st.success("No issues found (basic checks).")

# Generation logic
if generate_btn and uploaded_files:
    for f in uploaded_files:
        try:
            raw = f.read().decode("utf-8")
            obj = json.loads(raw)
            detected = detect_platform(obj) if platform == "Auto-detect" else platform
            valid, errors, normalized = validate_json_for_platform(obj, detected)
            pipeline_name = human_pipeline_name(obj, detected)
            job_id = str(uuid.uuid4())[:8]
            st.session_state.jobs[job_id] = {
                "file": f.name,
                "platform": detected,
                "pipeline": pipeline_name,
                "status": "started",
                "created": datetime.utcnow().isoformat(),
                "md": None,
                "docx": None,
                "confidence": None
            } 
            # If backend is configured, call it
            if USE_BACKEND:
                try:
                    resp = call_backend_generate(normalized, detected, pipeline_name, doc_type, out_format.lower())
                    job_id = resp.get("jobId", job_id)
                    st.session_state.jobs[job_id] = {
                        "file": f.name,
                        "platform": detected,
                        "pipeline": pipeline_name,
                        "status": "running",
                        "job_meta": resp
                    }
                    st.info(f"Started job {job_id} (backend).")
                except Exception as e:
                    st.error(f"Backend generation failed: {e}. Falling back to local generator.")
                    # fallback to local
                    md = simple_local_generate_markdown(normalized, detected, pipeline_name, doc_type)
                    docx_bio = markdown_to_docx(md)
                    st.session_state.jobs[job_id].update({"status": "completed", "md": md, "docx": docx_bio, "confidence": 0.7})
            else:
                # Local fallback generator
                md = simple_local_generate_markdown(normalized, detected, pipeline_name, doc_type)
                docx_bio = markdown_to_docx(md)
                st.session_state.jobs[job_id].update({"status": "completed", "md": md, "docx": docx_bio, "confidence": 0.7})
                st.success(f"Generated doc for {pipeline_name} (job {job_id}).")
        except Exception as e:
            st.error(f"Failed to process {getattr(f,'name','unknown')}: {e}")

# Poll backend results for running jobs (if backend enabled)
if USE_BACKEND:
    for jid, job in list(st.session_state.jobs.items()):
        if job.get("status") in ("running", "started") and job.get("job_meta"):
            try:
                res = call_backend_result(job.get("job_meta", {}).get("jobId") or jid)
                if res.get("status") == "completed":
                    st.session_state.jobs[jid].update({
                        "status": "completed",
                        "md": res["output"].get("markdown"),
                        "docx": None,  # you can fetch docx URL if provided
                        "confidence": res.get("confidence", 0.8),
                        "output_meta": res.get("output")
                    })
            except Exception:
                pass  # ignore polling errors for now

# Jobs panel
st.subheader("Generation Jobs")
if st.session_state.jobs:
    for jid, job in st.session_state.jobs.items():
        with st.expander(f"Job {jid} — {job['pipeline']} ({job['platform']}) — {job['status']}"):
            st.write("File:", job.get("file"))
            st.write("Pipeline:", job.get("pipeline"))
            st.write("Status:", job.get("status"))
            st.write("Created:", job.get("created"))
            if job.get("status") == "completed":
                md = job.get("md")
                if md:
                    st.markdown("### Preview")
                    st.markdown(md)
                    st.write("Confidence:", job.get("confidence"))
                    st.download_button(f"Download Markdown — {job['pipeline']}.md", data=md, file_name=f"{job['pipeline']}.md", mime="text/markdown")
                    docx_bio = job.get("docx")
                    if docx_bio:
                        st.download_button(f"Download DOCX — {job['pipeline']}.docx", data=docx_bio.getvalue(), file_name=f"{job['pipeline']}.docx")
                    else:
                        # convert on the fly
                        if st.button(f"Convert & Download DOCX — {job['pipeline']}"):
                            docx_stream = markdown_to_docx(md)
                            st.download_button(f"Download DOCX — {job['pipeline']}.docx", data=docx_stream.getvalue(), file_name=f"{job['pipeline']}.docx")
            elif job.get("status") in ("running", "started"):
                st.info("Job in progress. Results will appear here when complete.")
else:
    st.info("No jobs created yet. Upload a pipeline JSON and click Generate Docs.")

# Footer
st.markdown("---")
st.markdown("MetaMinds POC — Streamlit Frontend · Use Azure OpenAI for production LLM calls · Keep secrets out of uploads.")
