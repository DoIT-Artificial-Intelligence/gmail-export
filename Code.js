// --- CONFIGURATION ---
const props = PropertiesService.getScriptProperties();
const CONFIG = {
  MATTER_ID: props.getProperty("MATTER_ID"),
  TARGET_USER: props.getProperty("TARGET_USER"),
  
  // Folder ID for the extracted MBOX file
  MBOX_FOLDER_ID: props.getProperty("MBOX_FOLDER_ID")
};

/**
 * Initiates two Google Vault exports (Full and 28-day) in parallel,
 * polls for their completion, downloads the ZIPs, and saves the .mbox files to Drive.
 */
function exportMailboxAndSave() {
  const TOKEN = ScriptApp.getOAuthToken();
  const mboxFolder = DriveApp.getFolderById(CONFIG.MBOX_FOLDER_ID);
  
  const jobs = [
    { type: "28day", status: "PENDING", exportId: null, completedExportData: null },
    { type: "full",  status: "PENDING", exportId: null, completedExportData: null }
  ];

  try {
    const exportUrl = `https://vault.googleapis.com/v1/matters/${CONFIG.MATTER_ID}/exports`;
    const now = new Date();
    const twentyEightDaysAgo = new Date();
    twentyEightDaysAgo.setDate(now.getDate() - 28);

    // 1. Initiate Exports in Parallel
    jobs.forEach(job => {
      Logger.log(`Initiating ${job.type} export for User: ${CONFIG.TARGET_USER}...`);
      
      const payload = {
        name: `Gmail Export (${job.type}) - ` + now.toISOString(),
        query: {
          corpus: "MAIL",
          dataScope: "ALL_DATA",
          searchMethod: "ACCOUNT",
          accountInfo: { emails: [CONFIG.TARGET_USER] }
        },
        exportOptions: { mailOptions: { exportFormat: "MBOX" } }
      };

      if (job.type === "28day") {
        payload.query.startTime = twentyEightDaysAgo.toISOString();
        payload.query.endTime = now.toISOString();
      }

      const createResponse = UrlFetchApp.fetch(exportUrl, {
        method: "post",
        contentType: "application/json",
        headers: { Authorization: `Bearer ${TOKEN}` },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      if (createResponse.getResponseCode() !== 200) {
        throw new Error(`Failed to create ${job.type} export. Code: ${createResponse.getResponseCode()} | Response: ${createResponse.getContentText()}`);
      }

      const exportData = JSON.parse(createResponse.getContentText());
      job.exportId = exportData.id;
      job.status = "IN_PROGRESS";
      Logger.log(`${job.type} export initiated. Export ID: ${job.exportId}`);
    });

    // 2. Poll for Completion (Parallel Check)
    for (let i = 0; i < 30; i++) {
      const allDone = jobs.every(j => j.status === "COMPLETED" || j.status === "FAILED");
      if (allDone) break;

      Logger.log(`Waiting 2 minutes before check #${i + 1}...`);
      Utilities.sleep(120000);

      jobs.forEach(job => {
        if (job.status === "IN_PROGRESS") {
          const statusUrl = `https://vault.googleapis.com/v1/matters/${CONFIG.MATTER_ID}/exports/${job.exportId}`;
          const statusResponse = UrlFetchApp.fetch(statusUrl, {
            method: "get",
            headers: { Authorization: `Bearer ${TOKEN}` },
            muteHttpExceptions: true
          });

          job.completedExportData = JSON.parse(statusResponse.getContentText());
          job.status = job.completedExportData.status;
          Logger.log(`${job.type} Export Status: ${job.status}`);
        }
      });
    }

    // 3. Process Completed Jobs
    jobs.forEach(job => {
      if (job.status !== "COMPLETED") {
        Logger.log(`WARNING: Job ${job.type} did not complete (Status: ${job.status}). Skipping download.`);
        return;
      }

      if (job.completedExportData.cloudStorageSink && job.completedExportData.cloudStorageSink.files) {
        const files = job.completedExportData.cloudStorageSink.files;
        Logger.log(`Processing files for ${job.type} export...`);

        files.forEach(file => {
          const bucket = file.bucketName;
          const objectName = file.objectName;
          const fileName = objectName.split('/').pop();

          if (!fileName.toLowerCase().endsWith('.zip')) return;

          Logger.log(`Checking file size for ${job.type}: ${fileName}`);
          const downloadUrl = `https://storage.googleapis.com/storage/v1/b/${bucket}/o/${encodeURIComponent(objectName)}?alt=media`;
          
          const totalSize = getFileSize(downloadUrl, TOKEN);
          const sizeInMB = (totalSize / (1024 * 1024)).toFixed(2);
          Logger.log(`Total file size for ${job.type}: ${totalSize} bytes (${sizeInMB} MB)`);

          const targetMboxName = `${CONFIG.TARGET_USER}_${job.type}.mbox`;
          const targetZipName = `${CONFIG.TARGET_USER}_${job.type}_raw_export.zip`;

          // If file is large (>= 50MB), use chunked transfer for ZIP and skip unzip
          if (totalSize >= 50 * 1024 * 1024) {
            Logger.log(`${job.type} export is large (${sizeInMB} MB). Using chunked transfer for ZIP.`);
            
            // Delete existing raw zip
            const existingZips = mboxFolder.getFilesByName(targetZipName);
            while (existingZips.hasNext()) existingZips.next().setTrashed(true);
            
            transferLargeFile(downloadUrl, targetZipName, mboxFolder, TOKEN, totalSize);
            Logger.log(`SUCCESS: Saved ${targetZipName} via chunked transfer.`);
            return;
          }

          // Small files: Download normally and try to unzip
          const downloadResp = UrlFetchApp.fetch(downloadUrl, {
            method: "get",
            headers: { Authorization: `Bearer ${TOKEN}` },
            muteHttpExceptions: true
          });

          if (downloadResp.getResponseCode() === 200) {
            const zipBlob = downloadResp.getBlob();

            try {
              Logger.log(`Attempting to unzip ${job.type} export...`);
              const unzippedBlobs = Utilities.unzip(zipBlob);
              let mboxSaved = false;

              unzippedBlobs.forEach(innerBlob => {
                if (innerBlob.getName().toLowerCase().endsWith(".mbox")) {
                  // Delete existing mbox file
                  const existingFiles = mboxFolder.getFilesByName(targetMboxName);
                  while (existingFiles.hasNext()) existingFiles.next().setTrashed(true);

                  const savedFile = mboxFolder.createFile(innerBlob);
                  savedFile.setName(targetMboxName);
                  Logger.log(`SUCCESS: Saved ${targetMboxName} to Drive.`);
                  mboxSaved = true;
                }
              });

              if (!mboxSaved) Logger.log(`WARNING: No MBOX found in ${job.type} ZIP.`);

            } catch (zipErr) {
              Logger.log(`ERROR unzipping ${job.type} export: ${zipErr.message}. Falling back to ZIP save.`);
              
              // Delete existing raw zip
              const existingZips = mboxFolder.getFilesByName(targetZipName);
              while (existingZips.hasNext()) existingZips.next().setTrashed(true);

              const savedZip = mboxFolder.createFile(zipBlob);
              savedZip.setName(targetZipName);
              Logger.log(`SUCCESS: Saved fallback ${targetZipName} to Drive.`);
            }
          } else {
            Logger.log(`ERROR downloading ${job.type} export: ${downloadResp.getContentText()}`);
          }
        });
      }
    });

  } catch (e) {
    Logger.log("CRITICAL ERROR: " + e.message);
  }
}

/**
 * Gets the total file size from GCS using a Range: bytes=0-0 request.
 */
function getFileSize(url, token) {
  const resp = UrlFetchApp.fetch(url, {
    method: "get",
    headers: { 
      Authorization: `Bearer ${token}`,
      Range: "bytes=0-0" 
    },
    muteHttpExceptions: true
  });

  const contentRange = resp.getHeaders()["Content-Range"] || resp.getHeaders()["content-range"];
  if (contentRange) {
    const size = contentRange.split("/")[1];
    return parseInt(size);
  }
  
  // Fallback to Content-Length if Range wasn't supported as expected
  const contentLength = resp.getHeaders()["Content-Length"] || resp.getHeaders()["content-length"];
  if (contentLength) return parseInt(contentLength);
  
  return 0;
}

/**
 * Transfers a large file from GCS to Google Drive using 10MB chunks.
 */
function transferLargeFile(downloadUrl, targetFileName, mboxFolder, token, totalSize) {
  const CHUNK_SIZE = 10 * 1024 * 1024; // 10MB
  const folderId = mboxFolder.getId();

  Logger.log(`Initiating resumable upload for ${targetFileName} (${totalSize} bytes)...`);

  const metadata = {
    name: targetFileName,
    parents: [folderId]
  };

  const initResponse = UrlFetchApp.fetch(`https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true`, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify(metadata),
    muteHttpExceptions: true
  });

  if (initResponse.getResponseCode() !== 200) {
    throw new Error(`Failed to initiate resumable upload: ${initResponse.getContentText()}`);
  }

  const uploadUrl = initResponse.getHeaders()["Location"] || initResponse.getHeaders()["location"];

  let start = 0;
  while (start < totalSize) {
    const end = Math.min(start + CHUNK_SIZE - 1, totalSize - 1);
    const range = `bytes=${start}-${end}`;

    Logger.log(`Streaming chunk ${range} for ${targetFileName}...`);

    const chunkResp = UrlFetchApp.fetch(downloadUrl, {
      method: "get",
      headers: { 
        Authorization: `Bearer ${token}`,
        Range: range 
      },
      muteHttpExceptions: true
    });

    if (chunkResp.getResponseCode() !== 206 && chunkResp.getResponseCode() !== 200) {
      throw new Error(`Failed to download chunk ${range}: ${chunkResp.getContentText()}`);
    }

    const chunkBytes = chunkResp.getContent();
    const uploadResp = UrlFetchApp.fetch(uploadUrl, {
      method: "put",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Range": `bytes ${start}-${end}/${totalSize}`
      },
      payload: chunkBytes,
      muteHttpExceptions: true
    });

    if (uploadResp.getResponseCode() !== 200 && uploadResp.getResponseCode() !== 201 && uploadResp.getResponseCode() !== 308) {
      throw new Error(`Failed to upload chunk ${range}: ${uploadResp.getContentText()}`);
    }

    start += CHUNK_SIZE;
  }

  Logger.log(`Successfully completed transfer of ${targetFileName}`);
}
