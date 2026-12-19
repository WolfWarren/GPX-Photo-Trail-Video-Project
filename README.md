# GPX Photo Trail Video

This project creates a video showing photos along a recorded trail or route. It uses a GPX file and photo metadata to match pictures to locations along the route, then generates a video with a moving map and photos appearing at their corresponding locations.

## Getting Started

There are two ways to use this project:

**Use your own GPX file and photos**

Download or clone this repository, follow the installation instructions below, and use `trail_matcher.py` to generate the matching files and spreadsheet for your own trail.

**Recreate the example video**

A complete example project for the Arkansas River Trail is available as a separate download in the GitHub Releases section. It includes the GPX file, the example photos (cropped and aligned for the example video), matching data, spreadsheet settings, and scripts needed to recreate the example video.

After downloading and extracting the example project, follow the setup instructions in the Installation and Setup section below, including installing Python, FFmpeg, and the required Python packages if you haven't already.

Once setup is complete, open the extracted project folder in File Explorer. Click the folder's address bar, type `powershell`, and press Enter to open PowerShell in that folder.

Run:

```powershell
py build_video.py
```

**Skip `trail_matcher.py`** when recreating the included example unless you change the photos or GPX file. It rewrites `trail_photos.xlsx` and can erase hand edits, so back up the spreadsheet first.

Your result may differ slightly depending on installed fonts and the map tiles downloaded.

## Requirements

- **Python 3.14.6** (the version used for testing)
- **FFmpeg 9.0** (must be installed separately and available on your system PATH)
- A spreadsheet application such as Microsoft Excel or LibreOffice Calc
- A video player that supports MP4 files

PyCharm or another code editor can be useful, but is not required.

## Preparing Your Files

### Getting a GPX File

You'll need a GPX file containing the trail or route you want to use. An actual recording of your activity is ideal, but a GPX file following a similar route may also work.

Some useful resources:

- [AllTrails](https://www.alltrails.com/) and [Strava](https://www.strava.com/) – Options for recording and exporting activities as GPX files.
- [GPX Studio](https://gpx.studio/) – An online tool for viewing and editing GPX files.
- [Maps to GPX](https://mapstogpx.com/) – A tool that can generate a GPX file from a Google Maps route link.

### Preparing Your Photos

The project uses photo metadata to determine where photos belong along the trail.

GPS coordinates are used when available. If a photo doesn't contain GPS information, the project can attempt to estimate its location using timestamps and other photos.

**Make sure your phone or camera is set up to capture location and date/time information when taking photos.** On smartphones, this generally means enabling Location Services and allowing the camera app to access your location. If you're using a dedicated camera, check whether it supports GPS tagging or location data.

**Preserving the original photo metadata is important.** GPS coordinates and timestamps help the project match your photos to the correct locations along the route.

Some ways to transfer your photos while retaining their metadata include:

- Cloud storage services such as Google Drive, Dropbox, and iCloud.
- Emailing photos to yourself can also work, but make sure the original metadata stays attached. Some email services or transfer methods may compress images or strip metadata.

Smartphone photos generally contain useful GPS and timestamp information, provided those details haven't been removed during editing or sharing.

### Optional: Cropping and Aligning Photos

You can edit photos before running the project to control exactly how they look in the video.

- **Crop to your video shape.** Cropping photos to match your video's aspect ratio (for example, 9:16 for vertical video) gives you control over what is shown and what is left out.
- **Edit copies.** Keep your untouched originals somewhere safe and put the edited versions in the `photos` folder.
- **Keep the metadata.** Editing and exporting can remove the date, time and GPS data that the project relies on. Check that your edited photos still have them before running `trail_matcher.py`.
- **Keep filenames the same.** Spreadsheet settings are matched to photos by filename, including the extension. If you replace a photo after setting up the spreadsheet, use the same name, or your settings for that photo may be ignored.

## Installation and Setup

### 1. Install Python

Download and install Python from [python.org](https://www.python.org/downloads/).

During installation on Windows, make sure Python is available through the Python launcher (`py`).

### 2. Install FFmpeg

Download FFmpeg from [ffmpeg.org](https://ffmpeg.org/download.html) and follow the installation instructions for your operating system.

FFmpeg must be available on your system PATH so the project can use it to create the final video.

To verify the installation, open PowerShell and run:

```powershell
ffmpeg -version
```

### 3. Download the Project

Download or clone this repository to your computer.

If you want to recreate the Arkansas River Trail example, download and extract the complete example project from the [GitHub Releases](../../releases) section instead.

### 4. Organize Your Files

Place your GPX file in the main project folder and your photos in the `photos` folder.

The project folder should look similar to this:

```text
GPX Project/
│
├── photos/
│   ├── photo1.jpg
│   ├── photo2.jpg
│   └── photo3.jpg
│
├── trail_matcher.py
├── build_video.py
├── preview_frames.py
├── make_storyboard.py
├── video_details.py
├── requirements.txt
└── your_trail.gpx
```

The project also generates files such as `trail_matches.json` and `trail_photos.xlsx` during processing. These files are not included in the main software repository because they are generated for each user's photos and GPX file. They are included in the separate example project download.

### 5. Create a Virtual Environment and Install Dependencies

Open PowerShell in the project folder and run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install --upgrade pip
py -m pip install -r requirements.txt
```

This creates an isolated Python environment for the project and installs the required packages.

If PowerShell prevents activation because of its execution policy, run the following command to allow locally installed scripts for your user account:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

Then retry the environment activation command.

## Running the Project

Run the scripts from PowerShell while the virtual environment is activated and the current directory is the project folder.

### 1. Match Photos to the Trail

```powershell
py trail_matcher.py
```

This script reads the GPX file and photos, matches photos to locations along the route, and generates:

- `trail_matches.json` – Photo and trail matching information used by the video builder.
- `trail_photos.xlsx` – A spreadsheet containing the matched photos and settings for the video.

### 2. Review and Customize the Spreadsheet

Open `trail_photos.xlsx` in Excel or another compatible spreadsheet application.

The workbook is where you can review the photo matches and customize how the final video looks and behaves. It includes several tabs with different purposes:

**Photos tab**

- Review the photos detected by the project and their matched locations along the trail.
- Check the photo information and make adjustments where needed.
- Use the available photo-related fields to review how individual pictures are positioned and incorporated into the video.

**Settings tab**

This tab contains the primary options for customizing the video. These include settings related to:

- **Video appearance:** Customize the visual presentation of the trail and map.
- **Colors and styling:** Adjust the appearance of the trail and other visual elements.
- **Photo display:** Customize how photos appear in the video.
- **Overlays and visual elements:** Control the appearance of additional information displayed alongside the trail.
- **Timing and animation:** Adjust aspects of how the video progresses and displays its content.
- **Rendering quality:** Choose settings that affect the size and frame rate of the generated video.

**Advanced tab**

This tab contains additional options for users who want more control over specific aspects of the video generation process. These settings provide further customization beyond the primary options on the Settings tab.

The workbook includes descriptions and guidance for the available settings, including the options and values that can be selected. Review these instructions when making changes, particularly when adjusting settings you're unfamiliar with.

**Draft Mode**

The Settings tab also includes a Draft Mode option. When enabled, the project generates a lower-resolution video at a reduced frame rate. When Draft Length is set to 0, Draft Mode retains the full video length. You can also set a shorter duration to generate a quick preview of the beginning of the video. This is useful for checking the overall appearance, timing, and photo placement without waiting for a full-quality render.

When you're satisfied with the result, turn Draft Mode off before generating the final video.

Save the workbook after making any changes. The video-generation script reads the saved workbook settings when building the video.

### 3. Preview the Results (Optional)

A full render takes a while, so these three scripts let you check your work first. Save the spreadsheet before running them. All three need `trail_matches.json`, which is generated by `trail_matcher.py` or included with the example project.

#### Check the look: `preview_frames.py`

```powershell
py preview_frames.py
```

Draws up to five still frames using the same drawing code and spreadsheet settings as the video. Use it to check colors, fonts, the trail line, overlays and photo layout. The stills are always full size, even when Draft Mode is on.

It generates:

- `preview_1_intro.png` – the intro screen
- `preview_2_map.png` – the trail while it is moving
- `preview_3_photo.png` and `preview_4_photo.png` – two photo screens (number 4 only when there is a second photo to show)
- `preview_5_exit.png` – the ending
- `preview_contact_sheet.png` – the stills side by side

A screen that is turned off in your settings, such as the intro, has no still.

#### Check the order and placement: `make_storyboard.py`

```powershell
py make_storyboard.py
```

Generates `photo_storyboard.png`, with one panel per photo in the order it will appear, including any `Photo #` changes. Each panel shows the photo beside a map with its location circled, along with its filename and how far along the trail it is. Use it to spot photos that are out of order or in the wrong place. The `Storyboard Columns` setting controls how many panels go across.

#### Check the timing: `video_details.py`

```powershell
py video_details.py
```

Generates `video_details.xlsx`, a report of the planned video timeline without rendering any frames. It includes the total length, the settings the builder will use, your Photos tab entries and an analysis of each trail leg. Use it to see why the video is a certain length or why a leg moves or cross-fades. It follows Draft Mode, so the frame counts change when Draft Mode is on.

### 4. Build the Video

```powershell
py build_video.py
```

The script reads the GPX file, photo matches, and settings from the spreadsheet to generate the video.

The finished video is saved as an MP4 file in the project folder.

Rendering time depends on the length of the route, video settings, and computer performance. Higher-quality settings will generally take longer.

## Additional Notes

- An internet connection is needed to retrieve map background tiles.
- Photo GPS coordinates and timestamps are used to determine photo placement. Missing metadata may affect matching accuracy.
- Keep the original photos whenever possible, particularly if you plan to transfer or edit them before running the project.
- The project was tested on Windows using Python 3.14.6 and FFmpeg 9.0.
## Posting to Facebook and Instagram Reels

Social apps cover parts of a vertical video with buttons and captions, and phones trim the
edges on taller screens. A video can look perfect on a computer and lose things on a phone.
Plan your layout around a "safe area" and test before you post.

### Video shape
- Reels: set **Video Shape** to `vertical` (1080 x 1920, 9:16).
- Regular feed posts: 4:5 (1080 x 1350) or 3:4 (1080 x 1440) fit the feed best. Use
  `custom` with **Video Width** and **Video Height**.

### Safe area for a 1080 x 1920 Reel (approximate)
- Top: about 14% (roughly 270 px) can be covered by the app.
- Bottom: roughly 20-35% (400-670 px) can be covered by the caption and buttons.
- Sides: plan on about 6-10% (65-110 px) being trimmed on taller phones.
- Taller feed placements may also trim a few percent from the top and bottom.

These numbers vary by phone and app version. Always check on a real phone.

### Settings that help
- **Text Margin Left/Right** and **Text Margin Top/Bottom**: keep the title, distance counter
  and compass inside the safe area (for example 8-11 left/right, 15 top/bottom). Blank uses
  **Text Margin**.
- **Map Padding Left/Right**: leaves empty map beside the trail so it is not trimmed.
- **Photo Fill Style**: `pad` shows the whole photo. `crop` fills the frame but cuts the
  photo to fit, so a subject near an edge can be lost.
- **Frame Padding**: adds space around photos and the map. A small value keeps photos away
  from trimmed edges, at the cost of dark borders.
- The elevation profile sits at the bottom of the frame, where the caption and buttons can
  cover it. Consider turning it off for Reels.

### Photos
Photos with the subject near an edge, especially the bottom corners, are the most likely to
lose something. Keep your subject toward the middle when you take or crop the photo, or give
it extra margin.

### Test before posting
1. Render a draft, then the final video.
2. Play the MP4 on a computer.
3. Upload it as a private post or "Only me" Reel and watch it on your phone.
4. Adjust the margins and re-render if anything is covered or trimmed.

## Known Issues and Potential Future Features

The project is still evolving. The following are known areas for improvement and potential features. Some are relatively small usability fixes, while others would involve more substantial changes.

### Known Issues and Usability Improvements

- **Distance tracker display:** The distance detail pill may display the distance incorrectly or clip digits at certain size settings.
- **Distance tracker font color:** The font color setting may not be applied correctly and may instead reference the trail color.
- **Compass and distance tracker overlap:** The compass can overlap the distance tracker when both are positioned in the top-right corner.
- **Elevation overlay and trail visibility:** The soft-area elevation display can cover portions of the trail when using the overlay style. Additional map padding and positioning controls could help prevent this.
- **Elevation labels:** Photo pins and soft-area elevation displays currently include labels that could benefit from optional visibility settings.
- **Animated map zoom:** The camera can make abrupt movements when following small changes or turns in the trail. Smoother zoom and camera movement would improve the viewing experience.

### Potential Future Features

- **Additional map padding controls:** Separate top and bottom padding settings to provide more flexibility for positioning the trail and elevation display.
- **Photo numbering by trail order:** An option to number photos based on their order along the route rather than their chronological capture time. This would be especially useful when combining photos taken on different days.
- **Split-screen video layout:** An alternative video layout that displays the animated trail map in the top portion of the screen and one photo at a time in the bottom portion. Photos would appear when the trail reaches their corresponding waypoints, remaining visible until the next photo waypoint is reached.
- **Web-based version:** Potentially convert the project into a website, which could also make it easier to test and preview fonts and other visual settings.
- **Expanded color customization:** More flexible color controls, including the ability to use different colors for different portions of the trail.
- **Transit mode color coding:** An option to identify different forms of transportation along a route, such as walking, biking, or driving, and display each segment in a different color. This could include manually defined segments, automatic suggestions based on recorded speed, and an optional on-screen legend.

These ideas are not necessarily planned for a specific release. They represent opportunities to improve the project's flexibility, appearance, and functionality over time.

## Inspirations, Resources, and Acknowledgments

- [Rumbo](https://www.rumbo.world/home) – Inspired the concept of turning GPS trails into animated video recaps.
- [AllTrails](https://www.alltrails.com/) – A resource for discovering trails and obtaining GPX route files.
- [CARTO](https://carto.com/) – Provides the Dark Matter basemap tiles used in the project's default map style.
- [OpenStreetMap](https://www.openstreetmap.org/copyright) – Provides geographic data used in the basemap.

### Development Assistance

- [Claude](https://claude.ai/) and [ChatGPT](https://chatgpt.com/) – AI-assisted coding, troubleshooting, debugging, and development support.
- 
## License

The code is released under the MIT License; see `LICENSE`. The photos and GPX file in the example project download are not covered by that license and may not be reused without permission.
