FROM python:3.11-slim
WORKDIR /app
ENV PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1
RUN apt-get update && apt-get install -y --no-install-recommends ffmpeg ca-certificates \
    && rm -rf /var/lib/apt/lists/* \
    && python -m pip install --no-cache-dir openpyxl==3.1.5 xlwt==1.3.0
COPY docker_folder20.py run_folder_abuse.py run_live_abuse.py run_uploaded_batches.py download_reports.py export_catalog_abuse.py merge_abuse_status.py compare_clips.py review_clip_candidates.py clip_scan_launcher.py merge_clip_results.py clip_result_cache.py prepare_resume.py verify_clip_output.py drain_clips3.py stop_gpu_service.py /app/
ENTRYPOINT ["python","/app/docker_folder20.py"]
