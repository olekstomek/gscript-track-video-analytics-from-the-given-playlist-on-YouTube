# gscript-video-statistics-from-the-given-playlist-on-YouTube
This script retrieves information about movies in the playlist you provided and shows the statistics of those movies with the use of Google Sheets. Thanks to this, you can compare all videos from a given playlist.

The project with the use of Google Sheet and Google Apps Script allows you to check information on various parameters of videos in a given playlist using [YouTube Api](https://developers.google.com/youtube/v3/docs) (of course, they can be playlists on a different account than yours).
This was inspired by [this article](https://dev.to/rick_viscomi/using-sheets-and-the-youtube-api-to-track-video-analytics-6el) and I use part of this code, which you can check in the commit history.
Thanks to this, we can observe the popularity and interest in subsequent films, and whether they like them. They are measured:
- number of views,
- like,
- dislike,
- comments,
- duration of the video,
- likes per view,
- dislikes per view,
- percent likes,
- percent dislikes,
- comments per view.
  
In addition, you can see in the lines which movie the statistics are related to, along with a link to that movie, and information when the movie was published.
An option from the `YouTube stats` menu is added to the Google Sheet. You will find options here:
- adding the URL of the playlist you want to research,
- manual refresh of the recently added playlist,
- clearing the data in the sheet.

The data is presented with summary data and easy-to-read charts and illustrate what the script provides. See the following tabs: `Series Stats`, `Series Views`, `Series Stats per View`.

The script is automatically called by the trigger every specified time, so the data of the last playlist is always up to date. Google Sheet saves the history of file changes and you can also view historical data to compare them with the current ones, for example.

To use this solution, [copy my Google Sheet file](https://docs.google.com/spreadsheets/d/1HS97RilldRiW7dInC4NbJvbpgi-x4YXzQGF6nTBok7A/edit?usp=sharing) to your Google Drive and use [Google Apps Script](https://www.google.com/script/start/).

![alt text](images/YouTube_tracker_stats.gif "Gif how it works")
![alt text](images/YouTubeStats_1.png)
![alt text](images/YouTubeStats_2.png)
![alt text](images/YouTubeStats_3.png)
![alt text](images/YouTubeStats_4.png)
![alt text](images/YouTubeStats_5.png)

Notes:
- Playlists of any length are supported: the script asks the YouTube API for videos in batches of 50 (the API limit per request). Older versions failed with `The request specifies an invalid filter parameter` for playlists with more than 50 videos.
- Since December 2021 the YouTube API returns the number of dislikes only to the owner of the video, so column `E` (and the ratios `I`, `J`, `K` based on it) stays empty for most playlists.
- Private and deleted videos in the playlist are skipped.

Columns `H` to `L` are calculated by the script and written as values (shown as percents), not as sheet formulas:

| Column | Header | Value |
|---|---|---|
| `H` | L / V | likes / views |
| `I` | D / V | dislikes / views |
| `J` | % L | likes / (likes + dislikes) |
| `K` | % D | dislikes / (likes + dislikes) |
| `L` | C / V | comments / views |

A ratio cell stays empty when a value it needs is hidden by the API (for example dislikes, so `I`, `J` and `K` are empty for most playlists) or when a video has no views yet, instead of showing `#DIV/0!`.
The first refresh after updating the script replaces the old formulas in `H:L` with values; conditional formatting and the charts in the other tabs keep working.
