"""
Build lecture videos from PPTX slides + speaker notes.

Pipeline:
  1. Export slides as PNG images via PowerPoint COM
  2. Extract speaker notes via python-pptx
  3. Generate audio narration via pyttsx3 (Microsoft TTS)
  4. Assemble slide images + audio into MP4 via moviepy + ffmpeg

Output: Lectures/videos/LectureXX_*.mp4
"""

import os
import sys
import glob
import time
import comtypes.client
import pyttsx3
from pptx import Presentation
from moviepy import ImageClip, AudioFileClip, concatenate_videoclips

# ── Configuration ────────────────────────────────────────────────────────────
TTS_RATE = 155          # words per minute (slower = clearer)
TTS_VOICE_IDX = 0       # 0 = David (male), 1 = Zira (female)
SLIDE_PADDING = 1.5     # extra seconds of silence after each slide's audio
MIN_SLIDE_DURATION = 4  # minimum seconds per slide (for slides with no/short notes)
VIDEO_FPS = 1           # low fps fine for static slides — saves file size
FADE_DURATION = 0.3

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LECTURES_DIR = os.path.join(BASE_DIR, "Lectures")
VIDEO_DIR = os.path.join(LECTURES_DIR, "videos")
TMP_DIR = os.path.join(LECTURES_DIR, "video_tmp")


def export_slides_as_images(pptx_path, out_dir):
    """Export all slides as 1920x1080 PNG using PowerPoint COM via comtypes."""
    os.makedirs(out_dir, exist_ok=True)

    pp = comtypes.client.CreateObject("PowerPoint.Application")
    pres = pp.Presentations.Open(pptx_path, True, False, False)
    pres.Export(out_dir, "PNG", 1920, 1080)
    slide_count = pres.Slides.Count
    pres.Close()
    pp.Quit()

    images = []
    for i in range(1, slide_count + 1):
        img = os.path.join(out_dir, f"Slide{i}.PNG")
        if os.path.exists(img):
            images.append(img)
    return images


def extract_notes(pptx_path):
    """Extract speaker notes from each slide."""
    prs = Presentation(pptx_path)
    notes = []
    for slide in prs.slides:
        text = ""
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            text = tf.text.strip()
        notes.append(text)
    return notes


def generate_audio(text, output_wav, rate=TTS_RATE, voice_idx=TTS_VOICE_IDX):
    """Generate WAV audio from text using pyttsx3."""
    if not text or len(text.strip()) < 5:
        return None

    engine = pyttsx3.init()
    engine.setProperty('rate', rate)
    voices = engine.getProperty('voices')
    if voice_idx < len(voices):
        engine.setProperty('voice', voices[voice_idx].id)

    engine.save_to_file(text, output_wav)
    engine.runAndWait()
    engine.stop()

    if os.path.exists(output_wav) and os.path.getsize(output_wav) > 1000:
        return output_wav
    return None


def build_video(slide_images, audio_files, output_mp4, lecture_name=""):
    """Assemble slide images + audio into MP4."""
    clips = []

    for i, (img_path, audio_path) in enumerate(zip(slide_images, audio_files)):
        if audio_path and os.path.exists(audio_path):
            audio = AudioFileClip(audio_path)
            duration = audio.duration + SLIDE_PADDING
        else:
            audio = None
            duration = MIN_SLIDE_DURATION

        duration = max(duration, MIN_SLIDE_DURATION)

        clip = ImageClip(img_path, duration=duration)
        if audio:
            clip = clip.with_audio(audio)

        clips.append(clip)

    if not clips:
        print(f"  No clips to assemble!")
        return

    final = concatenate_videoclips(clips, method="compose")
    total_mins = final.duration / 60

    print(f"  Rendering {len(clips)} slides, {total_mins:.1f} min total...")
    final.write_videofile(
        output_mp4,
        fps=VIDEO_FPS,
        codec="libx264",
        audio_codec="aac",
        audio_bitrate="128k",
        preset="medium",
        threads=4,
        logger=None,
    )
    final.close()
    for c in clips:
        c.close()

    size_mb = os.path.getsize(output_mp4) / (1024 * 1024)
    print(f"  Saved: {output_mp4} ({size_mb:.1f} MB, {total_mins:.1f} min)")


def process_lecture(pptx_path):
    """Full pipeline for one lecture."""
    basename = os.path.splitext(os.path.basename(pptx_path))[0]
    short_name = basename.replace("Lecture", "L").split("_")[0]

    print(f"\n{'='*60}")
    print(f"Processing: {basename}")
    print(f"{'='*60}")

    # Directories
    slides_dir = os.path.join(TMP_DIR, f"{short_name}_slides")
    audio_dir = os.path.join(TMP_DIR, f"{short_name}_audio")
    os.makedirs(audio_dir, exist_ok=True)
    os.makedirs(VIDEO_DIR, exist_ok=True)

    # Step 1: Export slides
    print("  Step 1: Exporting slides as PNG...")
    slide_images = export_slides_as_images(pptx_path, slides_dir)
    print(f"    {len(slide_images)} slides exported")

    # Step 2: Extract notes
    print("  Step 2: Extracting speaker notes...")
    notes = extract_notes(pptx_path)
    notes_count = sum(1 for n in notes if n.strip())
    print(f"    {notes_count}/{len(notes)} slides have notes")

    # Step 3: Generate audio
    print("  Step 3: Generating audio narration...")
    audio_files = []
    for i, note_text in enumerate(notes):
        wav_path = os.path.join(audio_dir, f"slide_{i+1:02d}.wav")
        if note_text.strip():
            result = generate_audio(note_text, wav_path)
            audio_files.append(result)
            status = "OK" if result else "SKIP (too short)"
        else:
            audio_files.append(None)
            status = "no notes"
        print(f"    Slide {i+1:2d}: {status}")

    # Step 4: Assemble video
    print("  Step 4: Assembling video...")
    output_mp4 = os.path.join(VIDEO_DIR, f"{basename}.mp4")
    build_video(slide_images, audio_files, output_mp4, basename)


def main():
    # Find all lecture PPTX files
    lectures = {
        "L01": "Lecture01_WhyLocationMatters.pptx",
        "L02": "Lecture02_DataQualityEthics.pptx",
        "L03": "Lecture03_SpatialDataModels.pptx",
        "L04": "Lecture04_CRS_Projections.pptx",
        "L05": "Lecture05_SpatialRelationships.pptx",
        "L06": "Lecture06_VectorAnalysis.pptx",
        "L07": "Lecture07_CartographyEssentials.pptx",
        "L08": "Lecture08_RasterAnalysis.pptx",
        "L09": "Lecture09_HydrologicalAnalysis.pptx",
        "L10": "Lecture10_RiskAssessmentMCE.pptx",
    }

    # Allow specifying which lectures to process
    if len(sys.argv) > 1:
        targets = sys.argv[1:]
    else:
        targets = list(lectures.keys())

    for key in targets:
        if key not in lectures:
            print(f"Unknown lecture: {key}")
            continue
        pptx_path = os.path.join(LECTURES_DIR, lectures[key])
        if not os.path.exists(pptx_path):
            print(f"File not found: {pptx_path}")
            continue
        process_lecture(pptx_path)

    print(f"\n{'='*60}")
    print("All done!")
    print(f"Videos saved to: {VIDEO_DIR}")


if __name__ == "__main__":
    main()
