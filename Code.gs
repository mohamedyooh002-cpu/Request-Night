var ADMIN_USERNAME = "admin";
var ADMIN_PASSWORD = "admin";

function doGet(e) {
  if (e.parameter.page === "admin") {
    return HtmlService.createHtmlOutputFromFile("admin");
  }
  if (e.parameter.page === "player") {
    return HtmlService.createHtmlOutputFromFile("player");
  }
  if (e.parameter.page === "queue") {
    return HtmlService.createHtmlOutputFromFile("queue");
  }
  return HtmlService.createHtmlOutputFromFile("index"); // Default page
}


function searchYouTube(query) {
  var primaryKey = "AIzaSyDy2IoZW9Y0InvVJf8vTPzpyzd0UvFkV6g";
  var secondaryKey = "AIzaSyA6bEQOQ7xUIjOorkIhnkbf9jXsEhFTZYI";
  var apiKey = primaryKey;
  
  // Helper function to construct the URL for the search request.
  function constructSearchUrl(key) {
    return 'https://www.googleapis.com/youtube/v3/search?part=snippet&q=' +
           encodeURIComponent(query + " lyrics") +
           '&type=video&maxResults=10&key=' + key;
  }
  
  // Helper function to construct the URL for videos.list to get status info.
  function constructVideosUrl(videoIds, key) {
    return 'https://www.googleapis.com/youtube/v3/videos?part=status&id=' +
           videoIds.join(",") +
           '&key=' + key;
  }
  
  var searchUrl = constructSearchUrl(apiKey);
  var searchJson;
  try {
    var response = UrlFetchApp.fetch(searchUrl);
    searchJson = JSON.parse(response.getContentText());
    // If a quota error occurred, switch to the secondary key.
    if (searchJson.error && searchJson.error.errors) {
      var quotaExceeded = searchJson.error.errors.some(function(err) {
        return err.reason === "quotaExceeded";
      });
      if (quotaExceeded) {
        Logger.log("Quota exceeded with primary key. Switching to secondary key for search.");
        apiKey = secondaryKey;
        searchUrl = constructSearchUrl(apiKey);
        response = UrlFetchApp.fetch(searchUrl);
        searchJson = JSON.parse(response.getContentText());
      }
    }
  } catch (e) {
    Logger.log("Primary key fetch failed: " + e);
    apiKey = secondaryKey;
    searchUrl = constructSearchUrl(apiKey);
    response = UrlFetchApp.fetch(searchUrl);
    searchJson = JSON.parse(response.getContentText());
  }
  
  if (!searchJson.items || searchJson.items.length === 0) {
    return [];
  }
  
  // Extract video IDs from search results.
  var videoIds = searchJson.items.map(function(item) {
    return item.id && item.id.videoId ? item.id.videoId : null;
  }).filter(function(id) {
    return id !== null;
  });
  
  // Fetch the status for these videos to filter out non-embeddable ones.
  var videosUrl = constructVideosUrl(videoIds, apiKey);
  var videosJson;
  try {
    var vidsResponse = UrlFetchApp.fetch(videosUrl);
    videosJson = JSON.parse(vidsResponse.getContentText());
  } catch (e2) {
    Logger.log("Error fetching video statuses: " + e2);
    return [];
  }
  
  // Build a map: videoId -> embeddable status.
  var videoStatusMap = {};
  (videosJson.items || []).forEach(function(video) {
    if (video.id && video.status && typeof video.status.embeddable === "boolean") {
      videoStatusMap[video.id] = video.status.embeddable;
    }
  });
  
  // Filter search results to include only embeddable videos.
  var filteredItems = searchJson.items.filter(function(item) {
    var vid = item.id && item.id.videoId;
    return vid && videoStatusMap[vid] === true;
  });
  
  // Map the filtered items into the desired format.
  var results = filteredItems.map(function(item) {
    return {
      videoId: item.id.videoId,
      title: item.snippet.title || "Unknown Title",
      thumbnail: (item.snippet.thumbnails && item.snippet.thumbnails.default && item.snippet.thumbnails.default.url) || ""
    };
  });
  
  return results;
}

function submitSongRequest(userId, videoId, title) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  if (!sheet) {
    throw new Error("Sheet 'Requests' not found.");
  }
  
  // Get all rows of data.
  var data = sheet.getDataRange().getValues();
  
  // Check for an existing request with the same videoId.
  var duplicate = data.some(function(row) {
    return row[3] === videoId;
  });
  
  if (duplicate) {
    Logger.log("Duplicate request for videoId: " + videoId);
    return;
  }
  
  // Append a new row with a new Date(), userId, title, videoId, and "Pending" status.
  sheet.appendRow([new Date(), userId, title, videoId, "Pending"]);
}

function getUserRequests(userId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  
  var userRequests = data.filter(function(row) {
    return row[1] === userId && row[4] !== "Played";
  }).map(function(row) {
    return { songTitle: row[2], status: row[4] };
  });
  
  return userRequests;
}

function removeSongRequest(userId, songTitle) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  
  for (var i = 0; i < data.length; i++) {
    if (data[i][1] === userId && data[i][2] === songTitle) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function getPendingRequests() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  
  var pendingRequests = data.filter(function(row) {
    return row[4] && row[4].trim().toLowerCase() === "pending";
  }).map(function(row) {
    return {
      timestamp: formatTimestamp(row[0]),
      songTitle: row[2] || "Unknown Title",
      userId: row[1] || "Unknown User",
      songId: row[3] || "No ID",
      status: row[4]
    };
  });
  
  return pendingRequests;
}

function getApprovedRequests() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  
  var approvedRequests = data.filter(function(row) {
    return row[4] && row[4].trim().toLowerCase() === "approved";
  }).map(function(row) {
    return {
      timestamp: formatTimestamp(row[0]),
      songTitle: row[2] || "Unknown Title",
      userId: row[1] || "Unknown User",
      songId: row[3] || "No ID",
      status: row[4]
    };
  });
  
  return approvedRequests;
}

function updateStatus(songId, newStatus) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  var songIdColumn = 3;
  var statusColumn = 4;
  
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][songIdColumn]) === String(songId)) {
      sheet.getRange(i + 1, statusColumn + 1).setValue(newStatus);
      return;
    }
  }
}

function deleteRequest(songId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  var songIdColumn = 3;
  
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][songIdColumn]) === String(songId)) {
      sheet.deleteRow(i + 1);
      return;
    }
  }
}

function markAsPlaying(songId) {
  updateStatus(songId, "Playing");
}

function markAsPlayed(songId) {
  updateStatus(songId, "Played");
  deleteRequest(songId);
}

function formatTimestamp(isoString) {
  var date = new Date(isoString);
  return date.toLocaleString("en-US", {
    year: "numeric", month: "long", day: "numeric",
    hour: "2-digit", minute: "2-digit", second: "2-digit",
    hour12: true
  });
}

function markAllPlayingAsPlayed() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  var statusColumn = 4;
  
  for (var i = data.length - 1; i >= 0; i--) {
    if (data[i][statusColumn] && data[i][statusColumn].toString().trim().toLowerCase() === "playing") {
      var songId = data[i][3];
      updateStatus(songId, "Played");
      deleteRequest(songId); // Optional: also delete if you auto-delete Played songs.
    }
  }
}

function updateQueueOrder(newOrder) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  if (!sheet) return;
  
  var data = sheet.getDataRange().getValues();
  var songMap = {};
  
  data.forEach(function(row) {
    var songId = ("" + row[3]).trim();
    if (songId) {
      songMap[songId] = row;
    }
  });
  
  newOrder = newOrder.map(function(id) {
    return id.trim();
  });
  
  var updatedData = newOrder.map(function(songId) {
    return songMap[songId];
  }).filter(function(row) {
    return row !== undefined;
  });
  
  sheet.clearContents();
  
  updatedData.forEach(function(row) {
    sheet.appendRow(row);
  });
  
  return "Queue order updated!";
}

// --- New Function to Get a YouTube Video's Title using the YouTube Data API ---
function getYouTubeVideoTitle(videoId) {
  var primaryKey = "AIzaSyDy2IoZW9Y0InvVJf8vTPzpyzd0UvFkV6g";
  var secondaryKey = "AIzaSyA6bEQOQ7xUIjOorkIhnkbf9jXsEhFTZYI";
  var apiKey = primaryKey;
  
  // Helper function to build the videos.list URL.
  function constructUrl(key) {
    return "https://www.googleapis.com/youtube/v3/videos?part=snippet&id=" 
            + videoId + "&key=" + key;
  }
  
  var url = constructUrl(apiKey);
  var json;
  try {
    var response = UrlFetchApp.fetch(url);
    json = JSON.parse(response.getContentText());
    
    // If a quota error is detected, switch keys.
    if (json.error && json.error.errors) {
      var quotaExceeded = json.error.errors.some(function(err) {
        return err.reason === "quotaExceeded";
      });
      if (quotaExceeded) {
        Logger.log("Quota exceeded with primary key in getYouTubeVideoTitle. Switching to secondary key.");
        apiKey = secondaryKey;
        url = constructUrl(apiKey);
        response = UrlFetchApp.fetch(url);
        json = JSON.parse(response.getContentText());
      }
    }
  } catch (e) {
    Logger.log("Primary key fetch failed in getYouTubeVideoTitle: " + e);
    apiKey = secondaryKey;
    url = constructUrl(apiKey);
    response = UrlFetchApp.fetch(url);
    json = JSON.parse(response.getContentText());
  }
  
  if (!json.items || json.items.length === 0) {
    return "Unknown Title";
  }
  
  return json.items[0].snippet.title || "Unknown Title";
}

// Apps Script (server side)
function setPageStatus(status, message) {
  var properties = PropertiesService.getScriptProperties();
  properties.setProperty("pageStatus", status);
  properties.setProperty("closeMessage", message || "");
}

function getPageStatus() {
  var properties = PropertiesService.getScriptProperties();
  return {
    status: properties.getProperty("pageStatus") || "open",
    message: properties.getProperty("closeMessage") || "Requests are currently closed."
  };
}

function getNowPlaying() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  var playingSong = null;
  // Get the most recent row with status "Playing"
  for (var i = data.length - 1; i >= 0; i--) {
    if (data[i][4] === "Playing") {
      playingSong = data[i][2];
      break;
    }
  }
  return playingSong ? playingSong : "No song playing";
}

function getQueue() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Requests");
  var data = sheet.getDataRange().getValues();
  var queue = [];
  for (var i = 0; i < data.length; i++) {
    if (data[i][4] === "Approved") {
      queue.push(data[i][2]);
    }
  }
  return queue;
}

/**
 * Stores the given QR code URL in the script properties.
 * @param {string} url - The new QR code URL to store.
 */
function setQRCodeUrl(url) {
  if (url && typeof url === 'string') {
    PropertiesService.getScriptProperties().setProperty('QR_CODE_URL', url);
    return "QR Code URL set successfully.";
  } else {
    throw new Error("A valid URL string is required.");
  }
}

/**
 * Retrieves the QR code URL from the script properties.
 * @return {string|null} The stored QR code URL, or null if it hasn't been set.
 */
function getQRCodeUrl() {
  return PropertiesService.getScriptProperties().getProperty('QR_CODE_URL');
}

