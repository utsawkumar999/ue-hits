import asyncio
import logging
import os
import re
import html
import shutil
import tempfile
import pandas as pd
from telegram import Update, ReplyKeyboardMarkup, BotCommand
from telegram.constants import ParseMode
from telegram.error import Conflict, NetworkError
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters
from yt_dlp import YoutubeDL
from yt_dlp.utils import DownloadError, ExtractorError

MAX_TELEGRAM_CAPTION = 1024
MAX_TELEGRAM_FILESIZE = 5 * 1024 * 1024 * 1024
INSTAGRAM_COOKIES = os.environ.get("INSTAGRAM_COOKIES")
FFMPEG_AVAILABLE = shutil.which("ffmpeg") is not None
YTDLP_SOCKET_TIMEOUT = 240
YTDLP_RETRIES = 5

# Excel file load
script_dir = os.path.dirname(__file__)
excel_path = os.path.join(script_dir, "company_data.xlsx")

if not os.path.exists(excel_path):
    alt_path = os.path.join(script_dir, "telegram_bot", "company_data.xlsx")
    if os.path.exists(alt_path):
        excel_path = alt_path
    else:
        raise FileNotFoundError(
            f"company_data.xlsx not found at {excel_path} or {alt_path}.\n"
            "Please move company_data.xlsx into the same folder as bot.py or into Desktop\\telegram_bot."
        )

try:
    df = pd.read_excel(excel_path)
except Exception as error:
    raise RuntimeError(f"Unable to load Excel file: {error}") from error

TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "8202472831:AAE_iVrhIoFqprWiL6uiua5DrI8Eig2RblY")

if INSTAGRAM_COOKIES and not os.path.isfile(INSTAGRAM_COOKIES):
    logging.warning(
        "INSTAGRAM_COOKIES environment variable is set but file not found: %s",
        INSTAGRAM_COOKIES,
    )
    INSTAGRAM_COOKIES = None


def format_employee(row: pd.Series) -> str:
    lines = []
    for column, value in row.items():
        if pd.isna(value):
            continue
        label = column.replace("_", " ")
        lines.append(f"<b>{label}:</b> {value}")
    return "\n".join(lines)

VIDEO_URL_RE = re.compile(
    r'(https?://(?:www\.|m\.)?(?:youtube\.com|youtu\.be|instagram\.com|instagr\.am)[^\s<>"\)\']+)'
)


def get_help_text() -> str:
    return (
        "<b>Welcome to the Company Directory Bot!</b>\n\n"
        "You can use these commands:\n"
        "<b>/search</b> <Employee_ID | Name | Department> - Find employees by ID, name, or department.\n"
        "<b>/download</b>, <b>/downlod</b>, or <b>/dl</b> <YouTube or Instagram link> - Download video metadata and file.\n"
        "<b>/keyboard</b> - Show the command keyboard again if it disappears.\n"
        "<b>/info</b> - Show a summary of both Excel search and video download features.\n"
        "<b>Or just send a YouTube or Instagram video link directly</b> and the bot will process it.\n"
        "Supports YouTube watch URLs, youtu.be short links, Instagram reels, TV posts, and stories.\n"
        "<b>/departments</b> - See all departments and employee counts.\n"
        "\nExample story link:\n"
        "https://www.instagram.com/stories/username/1234567890123456789/\n"
        "<b>/stats</b> - View summary statistics.\n"
        "<b>/help</b> - Show this message again.\n"
        "\nFor Instagram stories, send a link like:\n"
        "https://www.instagram.com/stories/username/1234567890123456789/\n"
    )


def get_main_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [["/search", "/download"], ["/dl", "/downlod"], ["/info", "/help"], ["/departments", "/stats"], ["/keyboard"]],
        resize_keyboard=True,
        one_time_keyboard=False,
    )


def is_instagram_url(url: str) -> bool:
    lowercase = url.lower()
    return 'instagram.com' in lowercase or 'instagr.am' in lowercase


def is_instagram_story_url(url: str) -> bool:
    lowercase = url.lower()
    return '/stories/' in lowercase or '/story/' in lowercase


def get_yt_dlp_options(download: bool = False) -> dict:
    options = {
        'quiet': True,
        'no_warnings': True,
        'skip_download': not download,
        'noplaylist': True,
        'force_generic_extractor': False,
        'socket_timeout': YTDLP_SOCKET_TIMEOUT,
        'retries': YTDLP_RETRIES,
        'geo_bypass': True,
        'nocheckcertificate': True,
        'cachedir': False,
        'extractor_args': {
            'instagram': {
                'use_sqlite': False,
                'allow_unplayable_formats': True,
            }
        },
    }
    if INSTAGRAM_COOKIES and os.path.isfile(INSTAGRAM_COOKIES):
        options['cookiefile'] = INSTAGRAM_COOKIES
    if download:
        format_value = 'bestvideo[ext=mp4]+bestaudio[ext=m4a]/best[ext=mp4]/best' if FFMPEG_AVAILABLE else 'best[ext=mp4]/best'
        options.update({
            'format': format_value,
            'outtmpl': os.path.join(tempfile.gettempdir(), '%(id)s.%(ext)s'),
            'continuedl': True,
            'http_chunk_size': 1048576,
        })
        if FFMPEG_AVAILABLE:
            options['merge_output_format'] = 'mp4'
    return options


def format_upload_date(upload_date: str) -> str:
    if not upload_date or len(upload_date) != 8:
        return 'Unknown'
    return f"{upload_date[:4]}-{upload_date[4:6]}-{upload_date[6:]}"


def extract_video_url(text: str) -> str | None:
    if not text:
        return None
    match = VIDEO_URL_RE.search(text)
    if not match:
        return None
    url = match.group(1).strip('"\'<>[]()')
    return url.rstrip('.,!?:;')

def format_duration(seconds: int) -> str:
    if not seconds:
        return "Unknown"
    minutes, sec = divmod(int(seconds), 60)
    hours, minutes = divmod(minutes, 60)
    if hours:
        return f"{hours}h {minutes}m {sec}s"
    return f"{minutes}m {sec}s"


def format_size(size: int) -> str:
    if not size:
        return "Unknown"
    for unit in ["B", "KB", "MB", "GB"]:
        if size < 1024.0:
            return f"{size:.1f}{unit}"
        size /= 1024.0
    return f"{size:.1f}TB"


def shorten_text(text: str, max_length: int) -> str:
    if len(text) <= max_length:
        return text
    shortened = text[:max_length]
    if '\n' in shortened:
        shortened = shortened[:shortened.rfind('\n')]
    return shortened.rstrip() + '...'


def build_video_info(info: dict) -> str:
    parts = [
        f"<b>Title:</b> {html.escape(info.get('title', 'Unknown'))}",
        f"<b>Uploader:</b> {html.escape(info.get('uploader') or info.get('channel') or 'Unknown')}",
        f"<b>Uploader ID:</b> {html.escape(info.get('uploader_id', info.get('channel_id', 'Unknown')) or 'Unknown')}",
        f"<b>Source:</b> {html.escape(info.get('extractor', info.get('extractor_key', 'Unknown')))}",
        f"<b>URL:</b> {html.escape(info.get('webpage_url', info.get('url', 'Unknown')))}",
        f"<b>Type:</b> {html.escape(info.get('ie_key', info.get('extractor_key', 'Unknown')))}",
        f"<b>Duration:</b> {format_duration(info.get('duration'))}",
        f"<b>Upload date:</b> {format_upload_date(info.get('upload_date') or '')}",
        f"<b>View count:</b> {info.get('view_count', 'Unknown')}",
        f"<b>Likes:</b> {info.get('like_count', 'Unknown')}",
        f"<b>Comments:</b> {info.get('comment_count', 'Unknown')}",
        f"<b>Size:</b> {format_size(info.get('filesize') or info.get('filesize_approx'))}",
    ]

    description = info.get('description') or info.get('fulltitle') or ''
    clean_desc = html.escape(description.strip())
    if clean_desc:
        if len(clean_desc) > 700:
            clean_desc = clean_desc[:700].rsplit(' ', 1)[0] + '...'
        parts.append(f"<b>Description:</b>\n{clean_desc}")

    return "\n".join(parts)


def extract_info(url: str) -> dict:
    ydl_opts = get_yt_dlp_options(download=False)
    with YoutubeDL(ydl_opts) as ydl:
        info = ydl.extract_info(url, download=False)
    if info.get('_type') == 'playlist':
        raise ValueError('Playlist links are not supported. Please send a single video link.')
    return info


async def extract_info_async(url: str) -> dict:
    return await asyncio.to_thread(extract_info, url)


async def download_media_async(url: str, temp_dir: str, max_size: int | None = None) -> str:
    return await asyncio.to_thread(download_media, url, temp_dir, max_size)


def download_media(url: str, temp_dir: str, max_size: int | None = None) -> str:
    def run_download(opts: dict):
        with YoutubeDL(opts) as ydl:
            info = ydl.extract_info(url, download=True)
        final_ext = info.get('ext') or 'mp4'
        filepath = os.path.join(temp_dir, f"{info['id']}.{final_ext}")
        if not os.path.exists(filepath):
            raise FileNotFoundError('Downloaded file not found after yt_dlp completed.')
        return filepath

    if max_size is None:
        ydl_opts = get_yt_dlp_options(download=True)
        ydl_opts['outtmpl'] = os.path.join(temp_dir, '%(id)s.%(ext)s')

        try:
            return run_download(ydl_opts)
        except DownloadError as error:
            message = str(error).lower()
            if 'timed out' in message or 'timeout' in message or 'socket timeout' in message:
                logging.warning('Download timeout detected for %s, retrying with lower-quality direct mp4', url)
                fallback_opts = get_yt_dlp_options(download=True)
                fallback_opts['outtmpl'] = os.path.join(temp_dir, '%(id)s.%(ext)s')
                fallback_opts['format'] = 'best[ext=mp4]/best'
                fallback_opts.pop('merge_output_format', None)
                return run_download(fallback_opts)
            raise

    formats_to_try = [
        'best[ext=mp4][filesize<5G]/best',
        'bestvideo[ext=mp4][height<=360]+bestaudio[ext=m4a]/best[ext=mp4][height<=360]/best',
        'bestvideo[ext=mp4][height<=240]+bestaudio[ext=m4a]/best[ext=mp4][height<=240]/best',
        'bestvideo[ext=mp4][height<=180]+bestaudio[ext=m4a]/best[ext=mp4][height<=180]/best',
        'bestvideo[ext=mp4][height<=144]+bestaudio[ext=m4a]/best[ext=mp4][height<=144]/best',
        'worst[ext=mp4]/worst',
    ]

    last_error = None
    for format_value in formats_to_try:
        fallback_opts = get_yt_dlp_options(download=True)
        fallback_opts['outtmpl'] = os.path.join(temp_dir, '%(id)s.%(ext)s')
        fallback_opts['format'] = format_value
        try:
            filepath = run_download(fallback_opts)
            if os.path.getsize(filepath) <= max_size:
                return filepath
            logging.warning('Downloaded file is too large (%s bytes) for format %s', os.path.getsize(filepath), format_value)
            try:
                os.remove(filepath)
            except OSError:
                pass
        except DownloadError as error:
            last_error = error
            continue

    if last_error:
        raise last_error
    raise FileNotFoundError('Failed to download a version that fits the target size.')


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        get_help_text(),
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_keyboard(),
    )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        get_help_text(),
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_keyboard(),
    )

async def info_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "<b>Bot Features</b>\n\n"
        "• <b>Excel Data Lookup</b>: Use /search with an employee ID, name, or department to query the company spreadsheet.\n"
        "• <b>Video Download</b>: Use /download with a YouTube or Instagram link, or send the link directly, to download video metadata and file.\n"
        "• <b>Departments</b>: See all departments and counts with /departments.\n"
        "• <b>Stats</b>: View summary statistics with /stats.\n",
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_keyboard(),
    )

async def keyboard_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Here are the available commands. Tap one to continue:",
        reply_markup=get_main_keyboard(),
    )

async def post_init(application: Application) -> None:
    await application.bot.set_my_commands([
        BotCommand("start", "Start the bot"),
        BotCommand("help", "Show help information"),
        BotCommand("info", "Show bot features summary"),
        BotCommand("search", "Search employees in Excel data"),
        BotCommand("download", "Download video metadata and file"),
        BotCommand("downlod", "Download video metadata and file"),
        BotCommand("dl", "Download video metadata and file"),
        BotCommand("departments", "List departments and employee counts"),
        BotCommand("stats", "Show company directory stats"),
        BotCommand("keyboard", "Show the bot command keyboard"),
    ])

async def search(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.args:
        await update.message.reply_text(
            "Please provide an Employee ID, name, or department.\nExample: /search 1024 or /search marketing",
            reply_markup=get_main_keyboard(),
        )
        return

    query = " ".join(context.args).strip()
    result = pd.DataFrame()

    if query.isdigit() and "Employee_ID" in df.columns:
        result = df[df["Employee_ID"].astype(str) == query]

    if result.empty:
        search_mask = pd.Series(False, index=df.index)
        for column in ["Name", "Department"]:
            if column in df.columns:
                search_mask = search_mask | df[column].astype(str).str.contains(query, case=False, na=False)
        result = df[search_mask]

    if result.empty:
        await update.message.reply_text(
            f"No records found for <b>{query}</b>.\nTry a different ID, name, or department.",
            parse_mode=ParseMode.HTML,
        )
        return

    if len(result) == 1:
        row = result.iloc[0]
        await update.message.reply_text(
            format_employee(row),
            parse_mode=ParseMode.HTML,
        )
        return

    summary_lines = []
    if len(result) > 15:
        summary_lines.append(f"Found {len(result)} results. Showing the first 15 matches:")
        result = result.head(15)
    else:
        summary_lines.append(f"Found {len(result)} matching employees:")

    for _, row in result.iterrows():
        summary_lines.append(
            f"<b>{row.get('Employee_ID', '')}</b> — {row.get('Name', '')} ({row.get('Department', '')})"
        )

    summary_lines.append("\nUse /search <Employee_ID> for a detailed result.")
    await update.message.reply_text(
        "\n".join(summary_lines),
        parse_mode=ParseMode.HTML,
    )

async def download(update: Update, context: ContextTypes.DEFAULT_TYPE):
    url = " ".join(context.args).strip() if context.args else ""
    if not url and update.message and update.message.text:
        url = extract_video_url(update.message.text)
    if not url and update.message and update.message.text:
        # Try again by stripping the command text if the URL was included on the same line.
        url = extract_video_url(re.sub(r'^/(download|downlod|dl)\s*', '', update.message.text, flags=re.IGNORECASE))

    if not url:
        await update.message.reply_text(
            "Please send a YouTube or Instagram link.\n"
            "Example: /download https://youtu.be/XYZ or /download https://www.instagram.com/reel/XYZ/\n"
            "Story example: /download https://www.instagram.com/stories/username/1234567890123456789/",
            reply_markup=get_main_keyboard(),
        )
        return

    status_message = await update.message.reply_text(
        "Processing your video link... Please wait while I fetch the info.",
        parse_mode=ParseMode.HTML,
    )

    try:
        info = await extract_info_async(url)
        await status_message.edit_text(
            "Metadata fetched. Downloading now... Please wait while I download your video.",
            parse_mode=ParseMode.HTML,
        )
    except ExtractorError as error:
        logging.exception("Extractor error for URL: %s", url)
        message = str(error)
        if is_instagram_url(url):
            if is_instagram_story_url(url):
                message = (
                    "Instagram story processing failed. Stories commonly require a logged-in session or cookies. "
                    "Set INSTAGRAM_COOKIES to a cookie file path and restart the bot, or try a public story URL."
                )
            else:
                message = (
                    "Instagram link processing failed. Instagram may require cookies or the content may be private. "
                    "Stories, reels, and TV posts often need a public URL or an Instagram cookie file. "
                    "Set INSTAGRAM_COOKIES to a cookie file path and restart the bot, or try a public post."
                )
        await status_message.edit_text(
            f"Unable to process the link: {html.escape(message)}",
            parse_mode=ParseMode.HTML,
        )
        return
    except Exception as error:
        logging.exception("Failed to extract info for URL: %s", url)
        await status_message.edit_text(
            f"Unable to process the link: {html.escape(str(error))}",
            parse_mode=ParseMode.HTML,
        )
        return

    info_text = shorten_text(build_video_info(info), MAX_TELEGRAM_CAPTION)
    filesize = info.get('filesize') or info.get('filesize_approx') or 0

    await status_message.edit_text(
        info_text + (f"\n\nThis download will be sent through Telegram, so I will keep the file under {format_size(MAX_TELEGRAM_FILESIZE)} if possible." 
        if filesize <= MAX_TELEGRAM_FILESIZE and filesize > 0 else
        "\n\nThis download will be sent through Telegram, so I will use a lower-resolution version if needed to fit the upload limit."),
        parse_mode=ParseMode.HTML,
    )

    temp_dir = tempfile.mkdtemp(prefix='video_dl_')
    try:
        media_path = await download_media_async(
            url,
            temp_dir,
            max_size=MAX_TELEGRAM_FILESIZE,
        )
        file_size = os.path.getsize(media_path)
        if file_size > MAX_TELEGRAM_FILESIZE:
            await status_message.edit_text(
                info_text + f"\n\nDownload succeeded but the file is still too large to send ({format_size(file_size)}).",
                parse_mode=ParseMode.HTML,
            )
            return

        if update.effective_chat and hasattr(context, 'bot'):
            await context.bot.send_chat_action(
                chat_id=update.effective_chat.id,
                action="upload_document",
            )
        await status_message.edit_text(
            "Download complete. Uploading your video to Telegram now...",
            parse_mode=ParseMode.HTML,
        )

        with open(media_path, 'rb') as media_file:
            await update.message.reply_document(
                document=media_file,
                filename=os.path.basename(media_path),
                caption=info_text,
                parse_mode=ParseMode.HTML,
            )
        await status_message.edit_text(
            f"Upload complete. Your video has been sent successfully ({format_size(file_size)}).",
            parse_mode=ParseMode.HTML,
        )
    except DownloadError as error:
        logging.exception("Download error for URL: %s", url)
        message = str(error)
        if 'timed out' in message.lower() or 'timeout' in message.lower() or 'socket timeout' in message.lower():
            message = (
                "The download timed out. Please try again, or use a faster network connection. "
                "If the problem persists, try a smaller or different video."
            )
            await status_message.edit_text(
                "Download failed due to a timeout. Please try again later or use a smaller video.",
                parse_mode=ParseMode.HTML,
            )
        elif is_instagram_url(url):
            if is_instagram_story_url(url):
                message = (
                    "Download failed. Instagram stories often require login cookies or a public story link. "
                    "Set INSTAGRAM_COOKIES to a valid cookie file path if possible."
                )
            else:
                message = (
                    "Download failed. Instagram may require authentication or cookies. "
                    "Stories, reels, and TV posts often need a public URL or an Instagram cookie file. "
                    "Ensure the content is public or set INSTAGRAM_COOKIES to a valid cookie file path."
                )
            await status_message.edit_text(
                f"Download failed: {html.escape(message)}",
                parse_mode=ParseMode.HTML,
            )
        else:
            await status_message.edit_text(
                f"Download failed: {html.escape(message)}",
                parse_mode=ParseMode.HTML,
            )
        return
    except Exception as error:
        logging.exception("Unexpected download error for URL: %s", url)
        await status_message.edit_text(
            f"Download failed: {html.escape(str(error))}",
            parse_mode=ParseMode.HTML,
        )
    finally:
        if os.path.exists(temp_dir):
            for file_name in os.listdir(temp_dir):
                try:
                    os.remove(os.path.join(temp_dir, file_name))
                except OSError:
                    pass
            try:
                os.rmdir(temp_dir)
            except OSError:
                pass

async def handle_link_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message or not update.message.text:
        return

    url = extract_video_url(update.message.text)
    if not url:
        return

    context.args = [url]
    await download(update, context)


async def departments(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if "Department" not in df.columns:
        await update.message.reply_text(
            "No Department column found in the dataset.",
            reply_markup=get_main_keyboard(),
        )
        return

    counts = df["Department"].fillna("Unknown").astype(str).value_counts()
    lines = [f"<b>{dept}</b>: {count}" for dept, count in counts.items()]
    await update.message.reply_text(
        "<b>Departments and employee counts</b>\n\n" + "\n".join(lines),
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_keyboard(),
    )

async def stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    total_employees = len(df)
    departments_count = df["Department"].nunique() if "Department" in df.columns else 0
    message = [
        f"<b>Company Directory Stats</b>",
        f"Total employees: <b>{total_employees}</b>",
        f"Departments: <b>{departments_count}</b>",
    ]

    if "Department" in df.columns:
        top_departments = df["Department"].value_counts().head(5)
        message.append("\nTop departments:")
        for dept, count in top_departments.items():
            message.append(f"<b>{dept}</b>: {count}")

    await update.message.reply_text(
        "\n".join(message),
        parse_mode=ParseMode.HTML,
        reply_markup=get_main_keyboard(),
    )

async def unknown(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Sorry, I don't recognize that command. Use /help to see available features.",
        reply_markup=get_main_keyboard(),
    )

if __name__ == "__main__":
    app = Application.builder().token(TOKEN).post_init(post_init).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("info", info_command))
    app.add_handler(CommandHandler("search", search))
    app.add_handler(CommandHandler("download", download))
    app.add_handler(CommandHandler("downlod", download))
    app.add_handler(CommandHandler("dl", download))
    app.add_handler(CommandHandler("departments", departments))
    app.add_handler(CommandHandler("stats", stats))
    app.add_handler(CommandHandler("keyboard", keyboard_command))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_link_message))
    app.add_handler(MessageHandler(filters.COMMAND, unknown))

    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s:%(message)s')

    try:
        app.run_polling()
    except Conflict:
        logging.error('Bot polling conflict: another instance is already using this token. Make sure only one bot runs at a time.')
    except NetworkError as error:
        logging.error('Network error starting bot: %s', error)
    except Exception as error:
        logging.error('Failed to start bot: %s', error)
