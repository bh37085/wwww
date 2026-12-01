function doGet() {
  return HtmlService.createHtmlOutputFromFile("index");
}

function saveChartRows(rows, sheetName) {
  if (!rows || rows.length === 0) return;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error("시트를 찾을 수 없습니다: " + sheetName);
  }

  const startRow = sheet.getLastRow() + 1;
  const numRows = rows.length;
  const numCols = rows[0].length;

  sheet.getRange(startRow, 1, numRows, numCols).setValues(rows);
}

function getLatestCharts() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const spotifySheet = spreadsheet.getSheetByName("스포티파이");
  return {
    apple: getLatestChartRows_(spreadsheet, "애플", 25),
    bugs: getLatestChartRows_(spreadsheet, "벅스", 100),
    spotify: spotifySheet
      ? getLatestChartRows_(spreadsheet, "스포티파이", 50)
      : []
  };
}

function getLatestChartRows_(spreadsheet, sheetName, limit) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error("시트를 찾을 수 없습니다: " + sheetName);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow === 0) return [];

  const startRow = Math.max(1, lastRow - limit + 1);
  return sheet
    .getRange(startRow, 1, lastRow - startRow + 1, 9)
    .getValues()
    .filter(function (row) {
      return row[1] !== "" && row[2] !== "";
    })
    .map(function (row) {
      return {
        date: String(row[0] || ""),
        rank: Number(row[1]),
        title: String(row[2]),
        artist: String(row[3] || ""),
        previousRank: row[4] === "" ? "" : Number(row[4]),
        artworkUrl: String(row[5] || ""),
        previewUrl: String(row[6] || ""),
        appleTrackId: String(row[7] || ""),
        spotifyTrackId: String(row[8] || "")
      };
    })
    .sort(function (a, b) {
      return a.rank - b.rank;
    });
}

function getPreviousRanks_(spreadsheet, sheetName, limit) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() === 0) return {};

  const lastRow = sheet.getLastRow();
  const rowCount = Math.min(lastRow, limit);
  const rows = sheet
    .getRange(lastRow - rowCount + 1, 1, rowCount, 4)
    .getValues();
  const ranks = {};

  rows.forEach(function (row) {
    if (row[1] !== "" && row[2] !== "") {
      ranks[getChartTrackKey_(row[2], row[3])] = Number(row[1]);
    }
  });
  return ranks;
}

function getChartTrackKey_(title, artist) {
  return String(title || "").trim().toLocaleLowerCase() +
    "\u0000" +
    String(artist || "").trim().toLocaleLowerCase();
}

function updateCharts() {
  const updateErrors = [];
  runChartUpdate_("apple", fetchAppleMusicKrChart, updateErrors);
  runChartUpdate_("bugs", fetchBugsChart100, updateErrors);
  runChartUpdate_("spotify", fetchSpotifyTop50KrChart, updateErrors);

  const charts = getLatestCharts();
  charts.updateErrors = updateErrors;
  return charts;
}

function runChartUpdate_(service, updateFunction, updateErrors) {
  try {
    updateFunction();
  } catch (error) {
    const details = error && error.stack ? error.stack : String(error);
    Logger.log(service + " 차트 업데이트 실패: " + details);
    updateErrors.push(service);
  }
}

function requestSubscriptionNotice(email) {
  const normalizedEmail = String(email || "").trim().toLowerCase();
  if (
    normalizedEmail.length > 254 ||
    !/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/i.test(normalizedEmail)
  ) {
    throw new Error("올바른 이메일 주소를 입력해 주세요.");
  }

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName("구독 알림");
  if (!sheet) {
    sheet = spreadsheet.insertSheet("구독 알림");
    sheet.getRange(1, 1, 1, 2).setValues([["신청일시", "이메일"]]);
    sheet.setFrozenRows(1);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const emails = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    const alreadyRegistered = emails.some(function (row) {
      return String(row[0] || "").trim().toLowerCase() === normalizedEmail;
    });
    if (alreadyRegistered) {
      return { alreadyRegistered: true };
    }
  }

  sheet.appendRow([new Date(), normalizedEmail]);
  return { alreadyRegistered: false };
}

function fetchAppleMusicKrChart() {
  const url =
    "https://rss.applemarketingtools.com/api/v2/kr/music/most-played/25/songs.json";
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

  if (response.getResponseCode() !== 200) {
    throw new Error(
      "Apple Music 차트 요청 실패. 상태 코드: " + response.getResponseCode()
    );
  }

  const json = JSON.parse(response.getContentText());
  const songs = json.feed && json.feed.results ? json.feed.results : [];
  if (songs.length === 0) {
    throw new Error("Apple Music 차트에서 곡 데이터를 찾지 못했습니다.");
  }

  const today = Utilities.formatDate(new Date(), "Asia/Seoul", "MM/dd");
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const previousRanks = getPreviousRanks_(spreadsheet, "애플", 25);

  // 시트 컬럼 구조: [수집 날짜, 순위, 곡명, 아티스트, 이전 순위, 커버, 미리듣기, Apple 곡 ID, Spotify 곡 ID]
  const rows = songs.map(function (song, index) {
    const rank = index + 1;
    const title = song.name || "";
    const artist = song.artistName || "";
    const prevRank = previousRanks[getChartTrackKey_(title, artist)] || "";
    const artworkUrl = song.artworkUrl100
      ? String(song.artworkUrl100).replace(/\/\d+x\d+bb\./, "/300x300bb.")
      : song.artwork && song.artwork.url
      ? String(song.artwork.url).replace("{w}", "300").replace("{h}", "300")
      : "";
    return [today, rank, title, artist, prevRank, artworkUrl, "", String(song.id || "")];
  });

  saveChartRows(rows, "애플");
  Logger.log("Apple Music KR 차트 저장 완료: " + rows.length + "곡");
}

function fetchBugsChart100() {
  const url = "https://music.bugs.co.kr/chart/track/realtime/total";
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

  if (response.getResponseCode() !== 200) {
    throw new Error(
      "벅스 차트 요청 실패. 상태 코드: " + response.getResponseCode()
    );
  }

  const html = response.getContentText("UTF-8");
  const trackRows = html.match(
    /<tr\b(?=[^>]*\browType=["']track["'])[^>]*>[\s\S]*?<\/tr>/gi
  ) || [];

  const rows = trackRows.map(function (trackRow) {
    const rankMatch = trackRow.match(
      /<div class="ranking">\s*<strong>\s*(\d+)\s*<\/strong>/i
    );
    const titleMatch = trackRow.match(
      /<p class="title"[^>]*>\s*<a\b[^>]*>([\s\S]*?)<\/a>/i
    );
    const artistBlockMatch = trackRow.match(
      /<p class="artist"[^>]*>([\s\S]*?)<\/p>/i
    );
    const artworkMatch = trackRow.match(
      /<img\b[^>]*\bsrc=["']([^"']+)["']/i
    );

    if (!rankMatch || !titleMatch || !artistBlockMatch) {
      throw new Error("벅스 차트 곡 정보를 읽지 못했습니다.");
    }

    const artistNames = [];
    const artistLinkPattern = /<a\b([^>]*)>([\s\S]*?)<\/a>/gi;
    let artistLinkMatch;
    while ((artistLinkMatch = artistLinkPattern.exec(artistBlockMatch[1]))) {
      if (!/\bclass=["'][^"']*\bmore\b/i.test(artistLinkMatch[1])) {
        artistNames.push(decodeBugsChartText_(artistLinkMatch[2]));
      }
    }

    const artist = artistNames.join(", ");
    const title = decodeBugsChartText_(titleMatch[1]);
    if (!title || !artist) {
      throw new Error("벅스 차트 곡명 또는 아티스트가 비어 있습니다.");
    }

    const artworkUrl = artworkMatch
      ? decodeBugsChartText_(artworkMatch[1]).replace(
          "/album/images/50/",
          "/album/images/500/"
        )
      : "";
    return [Number(rankMatch[1]), title, artist, artworkUrl];
  });

  if (rows.length !== 100) {
    throw new Error(
      "벅스 차트에서 100곡을 찾지 못했습니다. 확인된 곡 수: " + rows.length
    );
  }

  const today = Utilities.formatDate(new Date(), "Asia/Seoul", "MM/dd");
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const previousRanks = getPreviousRanks_(spreadsheet, "벅스", 100);
  const chartRows = rows.map(function (row) {
    const prevRank = previousRanks[getChartTrackKey_(row[1], row[2])] || "";
    return [today, row[0], row[1], row[2], prevRank, row[3], ""];
  });

  saveChartRows(chartRows, "벅스");
  Logger.log("벅스 차트 저장 완료: " + chartRows.length + "곡");
}

function fetchSpotifyTop50KrChart() {
  const url =
    "https://open.spotify.com/embed/playlist/37i9dQZEVXbNxXF4SkHj9F";
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

  if (response.getResponseCode() !== 200) {
    throw new Error(
      "Spotify 차트 요청 실패. 상태 코드: " + response.getResponseCode()
    );
  }

  const html = response.getContentText("UTF-8");
  const dataMatch = html.match(
    /<script id="__NEXT_DATA__" type="application\/json">([\s\S]*?)<\/script>/i
  );
  if (!dataMatch) {
    throw new Error("Spotify 페이지에서 플레이리스트 데이터를 찾지 못했습니다.");
  }

  const pageData = JSON.parse(dataMatch[1]);
  const entity =
    pageData &&
    pageData.props &&
    pageData.props.pageProps &&
    pageData.props.pageProps.state &&
    pageData.props.pageProps.state.data &&
    pageData.props.pageProps.state.data.entity;
  const tracks = entity && Array.isArray(entity.trackList)
    ? entity.trackList
    : [];

  if (tracks.length !== 50) {
    throw new Error(
      "Spotify 차트에서 50곡을 찾지 못했습니다. 확인된 곡 수: " +
        tracks.length
    );
  }

  const today = Utilities.formatDate(new Date(), "Asia/Seoul", "MM/dd");
  const previousRanks = getPreviousRanks_(
    SpreadsheetApp.getActiveSpreadsheet(),
    "스포티파이",
    50
  );
  const rows = tracks.map(function (track, index) {
    const title = track.title ? String(track.title).trim() : "";
    const artist = track.subtitle
      ? String(track.subtitle).replace(/\u00a0/g, " ").trim()
      : "";

    if (!title || !artist) {
      throw new Error(
        "Spotify 차트 " + (index + 1) + "위 곡 정보를 읽지 못했습니다."
      );
    }

    const prevRank = previousRanks[getChartTrackKey_(title, artist)] || "";
    const previewUrl =
      track.audioPreview && track.audioPreview.url
        ? String(track.audioPreview.url)
        : "";
    const spotifyTrackIdMatch = String(track.uri || "").match(
      /^spotify:track:([A-Za-z0-9]{22})$/
    );
    const spotifyTrackId = spotifyTrackIdMatch ? spotifyTrackIdMatch[1] : "";
    return [today, index + 1, title, artist, prevRank, "", previewUrl, "", spotifyTrackId];
  });

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet.getSheetByName("스포티파이")) {
    spreadsheet.insertSheet("스포티파이");
  }

  saveChartRows(rows, "스포티파이");
  Logger.log("Spotify KR 차트 저장 완료: " + rows.length + "곡");
}

function decodeBugsChartText_(html) {
  const namedEntities = {
    amp: "&",
    apos: "'",
    gt: ">",
    lt: "<",
    nbsp: " ",
    quot: '"'
  };

  return html
    .replace(/<[^>]*>/g, "")
    .replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, function (entity, value) {
      if (value.charAt(0) === "#") {
        const codePoint = value.charAt(1).toLowerCase() === "x"
          ? parseInt(value.substring(2), 16)
          : parseInt(value.substring(1), 10);
        return isFinite(codePoint) && codePoint >= 0 && codePoint <= 0x10ffff
          ? String.fromCodePoint(codePoint)
          : entity;
      }

      return Object.prototype.hasOwnProperty.call(
        namedEntities,
        value.toLowerCase()
      )
        ? namedEntities[value.toLowerCase()]
        : entity;
    })
    .replace(/\s+/g, " ")
    .trim();
}
