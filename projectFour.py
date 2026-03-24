import argparse
import os
import csv
import subprocess
from pymongo import MongoClient
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLSImage
import vimeo

VIMEO_TOKEN = "1c21797fbe85f53d510f8f6abab81e5d"
VIMEO_CLIENT_ID = "363402177015b2fa44efdd574575e24fa64b9328"
VIMEO_CLIENT_SECRET = (
    r"2Z5s8PmVuIM/zssahfk4nQGXBSlA8fPw9UasPkGt14UbLHbLQCFQFydP77o8K/"
    r"YLzls4R/tnpW+7+r5kctkRGYRrylUc/0SPYAXNrkHQSQUCBWante/fJ8xPWreFps8B"
)

client = vimeo.VimeoClient(
    token=VIMEO_TOKEN,
    key=VIMEO_CLIENT_ID,
    secret=VIMEO_CLIENT_SECRET
)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def connectDatabase(uri=None):
    return MongoClient(uri, serverSelectionTimeoutMS=3000)

def conversion(frames):
    fps = 24
    seconds = 60
    minutes = seconds * 60
    totalSeconds = frames / fps

    hour = int(totalSeconds // minutes)
    minute = int((totalSeconds % minutes) // 60)
    second = int(totalSeconds % seconds)
    leftover = totalSeconds - (hour*3600 + minute*60 + second)
    frame = int(leftover * fps)

    return f"{hour:02d}:{minute:02d}:{second:02d}:{frame:02d}"

def frames_to_tc(frames):
    return conversion(frames)

def tc_to_frames(tc):
    hh,mm,ss,ff = tc.split(":")
    fps = 24
    return int(hh)*fps*3600 + int(mm)*fps*60 + int(ss)*fps + int(ff)


def ffprobe(args):
    proc = subprocess.run(
        ["ffprobe", *args],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True
    )
    return proc.stdout.strip()

def get_embedded_timecode(videoPath):
    tc = ffprobe([
        "-v","quiet",
        "-show_entries","format=timecode",
        "-of","default=nokey=1:noprint_wrappers=1",
        videoPath
    ])
    return tc if tc else "00:00:00:00"

def parse_xytech_file(db, xyFile):
    coll = db["xytechImports"]
    with open(xyFile) as f:
        for line in f:
            line=line.strip()
            if line.startswith("/"):
                coll.insert_one({
                    "workorder": os.path.basename(xyFile),
                    "location": line
                })

def parse_baselight_file(db, blFile):
    coll = db["baselightImports"]
    with open(blFile) as f:
        for line in f:
            line=line.strip()
            if not line:
                continue

            parts=line.split()
            folder=None
            frames=[]

            for i,p in enumerate(parts):
                if p.isdigit():
                    folder=" ".join(parts[:i])
                    frames=parts[i:]
                    break

            if folder:
                for fr in frames:
                    if fr.isdigit():
                        coll.insert_one({"folder": folder, "frame": int(fr)})

def get_planeshifter_marks(db):
    return list(db["baselightImports"].find({"folder": {"$regex": "Planeshifter"}}))

def match_xytech(db, folder):
    for row in db["xytechImports"].find():
        suf = row["location"].split("/production/")[-1]
        if suf in folder:
            return row["location"]
    return None

def build_handle(frame, fps=24, sec=2):
    offset = fps * sec
    return max(0, frame - offset), frame + offset

def makeWatermark(inputVid, outputVid, text):
    fontfile = "times.ttf" 

    drawtext = (
        f"drawtext=fontfile='{fontfile}':"
        f"text='{text}':fontsize=67:"
        f"x=(w-text_w)/2:y=(h-text_h)/2:"
        f"fontcolor=pink:box=1:boxcolor=black@0.8:boxborderw=40"
    )

    proc = subprocess.run(
        ["ffmpeg","-y","-i",inputVid,"-vf",drawtext, outputVid],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
    )

    if proc.returncode != 0:
        raise RuntimeError(f"\nERROR applying watermark to {inputVid}:\n{proc.stderr}")

    if not os.path.exists(outputVid):
        raise RuntimeError(f"\nERROR: Watermarked file not created → {outputVid}")

def render_clip(video, startF, endF, fps, outFile):
    ss = startF / fps
    dur = (endF - startF) / fps
    subprocess.run(
        ["ffmpeg","-y","-ss",str(ss),"-i",video,"-t",str(dur), outFile],
        check=True
    )

def extract_thumbnail_from_video(videoPath, outThumb):
    subprocess.run(
        ["ffmpeg","-y","-i",videoPath,"-vframes","1","-vf","scale=96:74",outThumb],
        check=True
    )

def extract_start(f):
    try:
        return int(f.split("_")[1])
    except:
        return 0

def combine_existing_clips(outVid="combinedMarks.mp4"):
   
    files = os.listdir(SCRIPT_DIR)
    clips = [f for f in files if f.startswith("clip_") and f.endswith(".mp4")]

    if not clips:
        raise RuntimeError("\nERROR: No clip_*.mp4 files found to combine. Run --process first.")

    clips = sorted(clips, key=extract_start)

    list_path = os.path.join(SCRIPT_DIR, "concat_list.txt")
    with open(list_path,"w") as f:
        for c in clips:
            f.write(f"file '{c}'\n")

    out_path = os.path.join(SCRIPT_DIR, outVid)

    subprocess.run(
        ["ffmpeg","-y","-f","concat","-safe","0","-i",list_path,"-c","copy",out_path],
        check=True
    )

    print(f"\nCombined reel created → {out_path}")
    return out_path

def export_xls(rows, outXLS):
    wb=Workbook()
    ws=wb.active
    ws.title="Marks"

    ws.append(["Workorder","Location","Frame Range","Timecode Range","Thumbnail"])

    r=2
    for e in rows:
        ws.append([
            e["workorder"],
            e["location"],
            e["frame_range"],
            e["tc_range"],
            ""
        ])

        if os.path.exists(e["thumb"]):
            img = XLSImage(e["thumb"])
            ws.column_dimensions[get_column_letter(5)].width = 18
            ws.add_image(img, f"E{r}")

        r += 1

    wb.save(outXLS)
    print("\nSaved XLS:", outXLS)

def upload_vimeo_with_metadata(path):
    
    if os.path.isabs(path):
        video_path = path
    else:
        video_path = os.path.join(SCRIPT_DIR, path)

    if not os.path.exists(video_path):
        print(f"\nERROR: File not found for Vimeo upload: {video_path}")
        return None

    filename_no_ext = os.path.splitext(os.path.basename(video_path))[0]

    print(f"\nUploading to Vimeo: {video_path}")

    try:
        uri = client.upload(video_path)
    except Exception as err:
        raise RuntimeError(f"\nERROR uploading {video_path} to Vimeo:\n{err}")

    if not uri:
        raise RuntimeError(f"\nERROR: Vimeo returned empty URI for {video_path}")

    print(f"Your video URI is: {uri}")

    try:
        client.patch(uri, data={
            "name": filename_no_ext,
            "description": filename_no_ext
        })
    except Exception as err:
        print(f"WARNING: Could not update Vimeo metadata for {uri}: {err}")

    return uri


def get_videos_for_upload():

    files = os.listdir(SCRIPT_DIR)
    clip_files = [f for f in files if f.startswith("clip_") and f.endswith(".mp4")]
    clip_files = sorted(clip_files, key=extract_start)

    videos = clip_files.copy()

    if "combinedMarks.mp4" in files:
        videos.append("combinedMarks.mp4")

    return videos

def export_vimeo_csv(outCSV):
    try:
        resp = client.get("/me/videos").json()
    except Exception as err:
        raise RuntimeError(f"\nERROR fetching Vimeo video list:\n{err}")

    with open(outCSV,"w",newline="") as f:
        w=csv.writer(f)
        w.writerow(["Title","URI","Link","Status"])

        if "data" in resp:
            for v in resp["data"]:
                w.writerow([
                    v.get("name",""),
                    v.get("uri",""),
                    v.get("link",""),
                    v.get("status","")
                ])

    print("\nExported Vimeo CSV:", outCSV)

def process_video(db, video, outXLS, watermark_text=None):
    fps = 24

    embeddedTC = get_embedded_timecode(video)
    embeddedFrames = tc_to_frames(embeddedTC)

    marks = get_planeshifter_marks(db)
    rows=[]
    clips=[]

    if watermark_text:
        base = os.path.splitext(os.path.basename(video))[0]
        finalWM = f"{watermark_text}_{base}".upper()
    else:
        finalWM = None

    for m in marks:
        folder = m["folder"]
        frame  = m["frame"]

        startF, endF = build_handle(frame)

        xyLoc = match_xytech(db, folder) or "UNKNOWN"
        workorder = os.path.basename(xyLoc) if xyLoc!="UNKNOWN" else "UNKNOWN"

        startTC = frames_to_tc(embeddedFrames + tc_to_frames(frames_to_tc(startF)))
        endTC   = frames_to_tc(embeddedFrames + tc_to_frames(frames_to_tc(endF)))
        tcRange = f"{startTC}-{endTC}"

        frameRange = f"{startF}-{endF}"

        clipFile = f"clip_{startF}_{endF}.mp4"
        clipPath = os.path.join(SCRIPT_DIR, clipFile)

        render_clip(video, startF, endF, fps, clipPath)

        # Apply watermark if requested
        if finalWM:
            temp_path = os.path.join(SCRIPT_DIR, f"tmp_{clipFile}")
            os.rename(clipPath, temp_path)
            makeWatermark(temp_path, clipPath, finalWM)
            os.remove(temp_path)

        clips.append(clipFile)

        thumb = os.path.join(SCRIPT_DIR, f"thumb_{frame}.jpg")
        extract_thumbnail_from_video(clipPath, thumb)

        rows.append({
            "workorder": workorder,
            "location": xyLoc,
            "frame_range": frameRange,
            "tc_range": tcRange,
            "thumb": thumb
        })

    export_xls(rows, outXLS)
    return clips

def main():
    parser = argparse.ArgumentParser(description="Project Four")
    parser.add_argument("database")
    parser.add_argument("--xytech", nargs="+")
    parser.add_argument("--baselight", nargs="+")
    parser.add_argument("--process")
    parser.add_argument("--output")
    parser.add_argument("--watermark", type=str)
    parser.add_argument("--combineMarks", action="store_true")
    parser.add_argument("--vimeoUpload", action="store_true")
    parser.add_argument("--vimeoCSV")

    args = parser.parse_args()

    dbClient = connectDatabase()
    dbClient.admin.command("ping")
    db = dbClient[args.database]

    if args.xytech:
        for f in args.xytech:
            parse_xytech_file(db, f)

    if args.baselight:
        for f in args.baselight:
            parse_baselight_file(db, f)

    if args.process and args.output:
        process_video(db, args.process, args.output, watermark_text=args.watermark)

    if args.combineMarks:
        combine_existing_clips("combinedMarks.mp4")

    if args.vimeoUpload:
        videos = get_videos_for_upload()
        if not videos:
            print("\nNo clip_*.mp4 or combinedMarks.mp4 files found to upload.")
        else:
            for v in videos:
                upload_vimeo_with_metadata(v)

    if args.vimeoCSV:
        export_vimeo_csv(args.vimeoCSV)

    print("\nCompleted!")

if __name__ == "__main__":
    main()
