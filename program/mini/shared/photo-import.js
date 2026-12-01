(() => {
  const VIDEO_EXTENSIONS = new Set([
    ".mov",
    ".mp4",
    ".m4v",
    ".avi",
    ".mkv",
    ".mts",
    ".m2ts",
    ".mpeg",
    ".mpg",
    ".wmv",
    ".3gp",
    ".webm",
    ".hevc",
  ]);

  const getAscii = (view, offset, length) => {
    let out = "";
    for (let i = 0; i < length; i += 1) {
      const code = view.getUint8(offset + i);
      if (code === 0) break;
      out += String.fromCharCode(code);
    }
    return out;
  };

  const readExifTagString = (view, tiffStart, ifdOffset, tagId, littleEndian) => {
    const entryCount = view.getUint16(ifdOffset, littleEndian);
    for (let i = 0; i < entryCount; i += 1) {
      const entryOffset = ifdOffset + 2 + i * 12;
      const tag = view.getUint16(entryOffset, littleEndian);
      if (tag !== tagId) continue;
      const type = view.getUint16(entryOffset + 2, littleEndian);
      const count = view.getUint32(entryOffset + 4, littleEndian);
      const valueOffset = view.getUint32(entryOffset + 8, littleEndian);
      if (type !== 2 || count === 0) return null;
      if (count <= 4) {
        return getAscii(view, entryOffset + 8, count);
      }
      const absolute = tiffStart + valueOffset;
      if (absolute + count > view.byteLength) return null;
      return getAscii(view, absolute, count);
    }
    return null;
  };

  const readExifTagOffset = (view, ifdOffset, tagId, littleEndian) => {
    const entryCount = view.getUint16(ifdOffset, littleEndian);
    for (let i = 0; i < entryCount; i += 1) {
      const entryOffset = ifdOffset + 2 + i * 12;
      const tag = view.getUint16(entryOffset, littleEndian);
      if (tag !== tagId) continue;
      const type = view.getUint16(entryOffset + 2, littleEndian);
      const valueOffset = view.getUint32(entryOffset + 8, littleEndian);
      if (type !== 4) return null;
      return valueOffset;
    }
    return null;
  };

  const readCaptureTimestamp = (view) => {
    if (view.byteLength < 8) return null;
    const endian = getAscii(view, 0, 2);
    if (endian !== "II" && endian !== "MM") return null;
    const littleEndian = endian === "II";
    if (view.getUint16(2, littleEndian) !== 42) return null;
    const ifd0 = view.getUint32(4, littleEndian);
    const exifIfd = readExifTagOffset(view, ifd0, 0x8769, littleEndian);
    if (!exifIfd) return null;
    // DateTimeOriginal is capture time. IFD0 DateTime (0x0132) may instead
    // describe editing/export, so it must not stand in for a capture date.
    const dateString = readExifTagString(view, 0, exifIfd, 0x9003, littleEndian);
    const match = /^(\d{4}):(\d{2}):(\d{2}) (\d{2}):(\d{2})(?::(\d{2}))?\s*$/.exec(dateString || "");
    if (!match) return null;
    const [, y, m, d, hh, mm, ss = "0"] = match;
    const parts = [y, m, d, hh, mm, ss].map(Number);
    const [year, month, day, hours, minutes, seconds] = parts;
    // Keep the camera's wall-clock date/time in the filename; do not convert
    // an offset to UTC and move a late-evening photo into another day.
    const date = new Date(Date.UTC(year, month - 1, day, hours, minutes, seconds));
    const actual = [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate(),
      date.getUTCHours(), date.getUTCMinutes(), date.getUTCSeconds()];
    return parts.every((part, i) => part === actual[i]) ? [y, m, d, hh, mm].join("-") : null;
  };

  const readExifTimestampFromBuffer = (buffer) => {
    const view = new DataView(buffer);
    if (view.byteLength < 4 || view.getUint16(0, false) !== 0xffd8) return null;
    let offset = 2;
    while (offset + 4 <= view.byteLength) {
      if (view.getUint8(offset) !== 0xff) return null;
      const marker = view.getUint8(offset + 1);
      if (marker === 0xff) { offset += 1; continue; }
      if (marker === 0xd9 || marker === 0xda) break;
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        offset += 2;
        continue;
      }
      const length = view.getUint16(offset + 2, false);
      const end = offset + 2 + length;
      if (length < 2 || end > view.byteLength) return null;
      const start = offset + 4;
      // getAscii stops at NUL, so comparing its result with "Exif\0\0"
      // always rejected valid EXIF. Check the four letters and two bytes.
      if (marker === 0xe1 && length >= 8
        && getAscii(view, start, 4) === "Exif"
        && view.getUint8(start + 4) === 0 && view.getUint8(start + 5) === 0) {
        try {
          // TIFF offsets must stay within this APP1 segment, not reach into
          // image data or a later segment when metadata is malformed.
          const timestamp = readCaptureTimestamp(new DataView(buffer, start + 6, end - start - 6));
          if (timestamp) return timestamp;
        } catch (err) {
          // A broken EXIF block must not prevent reading a later valid block.
        }
      }
      // APP1 can hold XMP before EXIF; continue past unrelated metadata.
      offset = end;
    }
    return null;
  };

  const getPhotoTimestamp = async (file) => {
    try {
      const slice = file.slice(0, 256 * 1024);
      const buffer = await slice.arrayBuffer();
      const timestamp = readExifTimestampFromBuffer(buffer);
      if (timestamp) return { timestamp, source: "capture" };
    } catch (err) {
      // Unreadable/unsupported metadata uses the explicitly reported file-date fallback.
    }
    const date = new Date(file.lastModified);
    if (!Number.isFinite(date.getTime())) throw new Error(`No valid file date for ${file.name}.`);
    const pad = (value) => String(value).padStart(2, "0");
    const timestamp = [date.getFullYear(), pad(date.getMonth() + 1), pad(date.getDate()),
      pad(date.getHours()), pad(date.getMinutes())].join("-");
    return { timestamp, source: "file" };
  };

  const padSequence = (value) => String(value).padStart(4, "0");

  const listImageFileNames = async (resizedHandle, isImageFile) => {
    const names = new Set();
    if (!resizedHandle?.values) return names;
    for await (const entry of resizedHandle.values()) {
      if (entry.kind !== "file") continue;
      if (isImageFile && !isImageFile(entry.name)) continue;
      names.add(entry.name);
    }
    return names;
  };

  const sortTasksByOwnerAndName = (tasks) => {
    return tasks.sort((a, b) => {
      const ownerCmp = String(a.owner).localeCompare(String(b.owner), "de", { numeric: true });
      if (ownerCmp !== 0) return ownerCmp;
      return String(a.file?.name || "").localeCompare(String(b.file?.name || ""), "de", { numeric: true });
    });
  };

  const resizePhoto = async (file, maxSize, quality) => {
    const image = await createImageBitmap(file);
    try {
      const longSide = Math.max(image.width, image.height);
      const scale = longSide > maxSize ? maxSize / longSide : 1;
      const targetWidth = Math.max(1, Math.round(image.width * scale));
      const targetHeight = Math.max(1, Math.round(image.height * scale));
      const canvas = document.createElement("canvas");
      canvas.width = targetWidth;
      canvas.height = targetHeight;
      const ctx = canvas.getContext("2d");
      if (!ctx) throw new Error(`Could not create image canvas for ${file?.name || "photo"}.`);
      ctx.drawImage(image, 0, 0, targetWidth, targetHeight);
      const blob = await new Promise((resolve, reject) => {
        canvas.toBlob(
          (result) => result ? resolve(result) : reject(new Error(`Could not encode ${file?.name || "photo"} as JPEG.`)),
          "image/jpeg",
          quality,
        );
      });
      return blob;
    } finally {
      image.close?.();
    }
  };

  const findRawFolder = async (projectHandle, getNestedDirectory) => {
    const candidates = [
      ["photos", "raw"],
      ["photos", "Raw"],
      ["Photos", "raw"],
      ["Photos", "Raw"],
    ];
    for (const parts of candidates) {
      try {
        const handle = await getNestedDirectory(projectHandle, parts);
        return { handle, label: parts.join("/") };
      } catch (err) {
        // try next
      }
    }
    return null;
  };

  const collectRawTasks = async (rawHandle, isImageFile) => {
    const invalidFolders = [];
    const folders = [];
    for await (const entry of rawHandle.values()) {
      if (entry.kind !== "directory") continue;
      if (entry.name.length !== 3) {
        invalidFolders.push(entry.name);
        continue;
      }
      folders.push(entry);
    }
    if (invalidFolders.length) {
      throw new Error(`Raw folder names must be 3 chars: ${invalidFolders.join(", ")}`);
    }
    const tasks = [];
    const videoTasks = [];
    for (const folder of folders) {
      for await (const entry of folder.values()) {
        if (entry.kind !== "file") continue;
        if (isImageFile(entry.name)) {
          const file = await entry.getFile();
          tasks.push({
            owner: folder.name,
            file,
          });
          continue;
        }
        const lower = entry.name.toLowerCase();
        const dot = lower.lastIndexOf(".");
        const ext = dot === -1 ? "" : lower.slice(dot);
        if (!VIDEO_EXTENSIONS.has(ext)) continue;
        videoTasks.push({
          owner: folder.name,
          folderHandle: folder,
          fileHandle: entry,
          fileName: entry.name,
        });
      }
    }
    return { imageTasks: tasks, videoTasks };
  };

  const buildImportPlan = async (tasks) => {
    const counters = new Map();
    const plan = [];
    for (const task of tasks) {
      const { timestamp, source } = await getPhotoTimestamp(task.file);
      const counter = (counters.get(task.owner) || 0) + 1;
      counters.set(task.owner, counter);
      plan.push({
        ...task,
        filename: `${timestamp}_${task.owner}_${padSequence(counter)}.jpg`,
        dateSource: source,
      });
    }
    return plan;
  };

  const ensureResizedFolder = async (projectHandle, getNestedDirectory) => {
    const photosHandle =
      (await getNestedDirectory(projectHandle, ["photos"], { create: true }).catch(() => null))
      || (await getNestedDirectory(projectHandle, ["Photos"], { create: true }));
    return getNestedDirectory(photosHandle, ["resized"], { create: true }).catch(async () =>
      getNestedDirectory(photosHandle, ["Resized"], { create: true }));
  };

  const ensureVideosFolder = async (projectHandle, getNestedDirectory) => {
    const photosHandle =
      (await getNestedDirectory(projectHandle, ["photos"], { create: true }).catch(() => null))
      || (await getNestedDirectory(projectHandle, ["Photos"], { create: true }));
    return getNestedDirectory(photosHandle, ["videos"], { create: true }).catch(async () =>
      getNestedDirectory(photosHandle, ["Videos"], { create: true }));
  };

  const fileExists = async (dirHandle, name) => {
    try {
      await dirHandle.getFileHandle(name);
      return true;
    } catch (err) {
      return false;
    }
  };

  const sanitizeFolderName = (value) => {
    const cleaned = String(value || "")
      .trim()
      .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "_")
      .replace(/[.\s]+$/g, "");
    return cleaned || "tag";
  };

  const ensureUniqueFileName = async (dirHandle, fileName) => {
    if (!(await fileExists(dirHandle, fileName))) return fileName;
    const dot = fileName.lastIndexOf(".");
    const stem = dot === -1 ? fileName : fileName.slice(0, dot);
    const ext = dot === -1 ? "" : fileName.slice(dot);
    let counter = 1;
    while (counter < 1000) {
      const nextName = `${stem}-${counter}${ext}`;
      if (!(await fileExists(dirHandle, nextName))) return nextName;
      counter += 1;
    }
    return `${stem}-${Date.now()}${ext}`;
  };

  const isStaleHandleError = (err) => /state cached in an interface object/i.test(String(err?.message || ""));

  const withFreshDirectoryHandle = async (resolveHandle, action) => {
    let lastErr = null;
    for (let attempt = 0; attempt < 3; attempt += 1) {
      const handle = await resolveHandle();
      try {
        return await action(handle);
      } catch (err) {
        if (!isStaleHandleError(err)) throw err;
        lastErr = err;
      }
    }
    throw lastErr || new Error("Directory handle refresh failed.");
  };

  const getFileHandleFromPath = async (projectHandle, path) => {
    const parts = String(path || "")
      .split("/")
      .map((part) => part.trim())
      .filter(Boolean);
    if (!parts.length) return null;
    let current = projectHandle;
    for (let i = 0; i < parts.length - 1; i += 1) {
      current = await current.getDirectoryHandle(parts[i]);
    }
    return current.getFileHandle(parts[parts.length - 1]);
  };

  // Videos are moved out of photos/raw into photos/videos so the raw folders
  // hold only images. The raw file is removed only after the copy is verified.
  const moveRawVideos = async (projectHandle, getNestedDirectory, videoTasks = []) => {
    if (!videoTasks.length) return 0;
    const resolveVideosHandle = () => ensureVideosFolder(projectHandle, getNestedDirectory);
    let movedCount = 0;
    for (const task of videoTasks) {
      const sourceFile = await task.fileHandle.getFile();
      const prefixedName = `${String(task.owner || "").trim()}_${String(task.fileName || "").trim()}`;
      await withFreshDirectoryHandle(resolveVideosHandle, async (videosHandle) => {
        const target = await videosHandle.getFileHandle(prefixedName, { create: true });
        const writable = await target.createWritable();
        await writable.write(sourceFile);
        await writable.close();
        const savedFile = await target.getFile();
        if (savedFile.size !== sourceFile.size) {
          throw new Error(`Video copy verification failed for ${task.fileName}. Raw source was kept.`);
        }
      });
      await task.folderHandle.removeEntry(task.fileName);
      movedCount += 1;
    }
    return movedCount;
  };

  const getPhotoFile = async (photo, projectHandle) => {
    if (!photo) return null;
    try {
      if (photo.file) return photo.file;
      if (photo.fileHandle) return await photo.fileHandle.getFile();
    } catch (err) {
      // fall through to path lookup
    }
    if (projectHandle && photo.path) {
      try {
        const handle = await getFileHandleFromPath(projectHandle, photo.path);
        if (handle) return await handle.getFile();
      } catch (err) {
        // ignore
      }
    }
    return null;
  };

  const getPhotoFileName = (photo) => {
    if (!photo) return "photo.jpg";
    if (photo.file?.name) return photo.file.name;
    if (photo.fileHandle?.name) return photo.fileHandle.name;
    if (photo.path) {
      const parts = String(photo.path).split("/");
      return parts[parts.length - 1] || "photo.jpg";
    }
    return "photo.jpg";
  };

  const findPhotosRoot = async (projectHandle) => {
    try {
      const handle = await projectHandle.getDirectoryHandle("photos");
      return { handle, name: "photos" };
    } catch (err) {
      // ignore
    }
    try {
      const handle = await projectHandle.getDirectoryHandle("Photos");
      return { handle, name: "Photos" };
    } catch (err) {
      // ignore
    }
    const handle = await projectHandle.getDirectoryHandle("photos", { create: true });
    return { handle, name: "photos" };
  };

  const findExportRoot = async (photosHandle) => {
    try {
      const handle = await photosHandle.getDirectoryHandle("export");
      return { handle, name: "export" };
    } catch (err) {
      // ignore
    }
    try {
      const handle = await photosHandle.getDirectoryHandle("Export");
      return { handle, name: "Export" };
    } catch (err) {
      // ignore
    }
    const handle = await photosHandle.getDirectoryHandle("export", { create: true });
    return { handle, name: "export" };
  };

  const importRawPhotos = async (context) => {
    const {
      projectHandle,
      getNestedDirectory,
      isImageFile,
      setStatus,
      translate,
      resizeMax = 1920,
      resizeQuality = 0.85,
    } = context || {};
    const statusText = (key, fallback, values = {}) => (
      typeof translate === "function" ? translate(key, fallback, values) : fallback.replace(/\{(\w+)\}/g, (match, name) => String(values[name] ?? match))
    );

    if (!projectHandle) {
      setStatus?.(statusText("project_open_folder_first", "Open project folder first."));
      return null;
    }

    const raw = await findRawFolder(projectHandle, getNestedDirectory);
    if (!raw) {
      setStatus?.(statusText("status_missing_raw_photos", "Missing photos/raw. Expected three-letter subfolders such as pm1, pm2, pm3, or abc."));
      return null;
    }
    const { imageTasks, videoTasks } = await collectRawTasks(raw.handle, isImageFile);
    const movedVideoCount = await moveRawVideos(projectHandle, getNestedDirectory, videoTasks);
    if (!imageTasks.length) {
      if (movedVideoCount > 0) {
        return {
          resizedHandle: await ensureResizedFolder(projectHandle, getNestedDirectory),
          photoRootName: "photos/resized",
          count: 0,
          importedCount: 0,
          skippedCount: 0,
          fileDateCount: 0,
          movedVideoCount,
        };
      }
      setStatus?.(statusText("status_no_raw_images", "No raw images found."));
      return null;
    }
    const resizedHandle = await ensureResizedFolder(projectHandle, getNestedDirectory);
    const resolveResizedHandle = () => ensureResizedFolder(projectHandle, getNestedDirectory);

    const orderedTasks = sortTasksByOwnerAndName(imageTasks);
    const importPlan = await buildImportPlan(orderedTasks);
    const expectedNames = new Set(importPlan.map((task) => task.filename));
    const existingNames = await withFreshDirectoryHandle(
      resolveResizedHandle,
      (handle) => listImageFileNames(handle, isImageFile),
    );
    const unexpected = Array.from(existingNames).filter((name) => !expectedNames.has(name));
    if (unexpected.length) {
      throw new Error(
        `photos/resized contains unrelated files. Resume only works for interrupted runs. `
        + `Unexpected files: ${unexpected.slice(0, 8).join(", ")}${unexpected.length > 8 ? " ..." : ""}`,
      );
    }

    let importedCount = 0;
    let skippedCount = 0;
    let processedCount = 0;

    for (const task of importPlan) {
      if (existingNames.has(task.filename)) {
        skippedCount += 1;
        processedCount += 1;
        const pct = Math.round((processedCount / importPlan.length) * 100);
        setStatus?.(statusText("status_importing_photos", "Importing photos {processed}/{total} ({percent}%) • skipped {skipped}", { processed: processedCount, total: importPlan.length, percent: pct, skipped: skippedCount }));
        continue;
      }
      const blob = await resizePhoto(task.file, resizeMax, resizeQuality);
      if (!blob) {
        throw new Error(`Failed to resize ${task.file.name}`);
      }
      await withFreshDirectoryHandle(resolveResizedHandle, async (handle) => {
        const fileHandle = await handle.getFileHandle(task.filename, { create: true });
        const writable = await fileHandle.createWritable();
        await writable.write(blob);
        await writable.close();
      });
      existingNames.add(task.filename);

      importedCount += 1;
      processedCount += 1;
      const pct = Math.round((processedCount / importPlan.length) * 100);
      setStatus?.(statusText("status_importing_photos", "Importing photos {processed}/{total} ({percent}%) • skipped {skipped}", { processed: processedCount, total: importPlan.length, percent: pct, skipped: skippedCount }));
    }

    return {
      resizedHandle: await resolveResizedHandle(),
      photoRootName: "photos/resized",
      count: importPlan.length,
      fileDateCount: importPlan.filter((task) => task.dateSource === "file").length,
      importedCount,
      skippedCount,
      movedVideoCount,
    };
  };

  const exportTaggedPhotos = async (context) => {
    const {
      projectHandle,
      setStatus,
      photos,
      tagOptions,
      locale,
      translate,
    } = context || {};
    const statusText = (key, fallback, values = {}) => (
      typeof translate === "function" ? translate(key, fallback, values) : fallback.replace(/\{(\w+)\}/g, (match, name) => String(values[name] ?? match))
    );
    if (!projectHandle) throw new Error("Project folder is missing.");
    if (!Array.isArray(photos) || !photos.length) {
      return { count: 0, exportRootName: "photos/export" };
    }

    setStatus?.(statusText("status_preparing_export", "Preparing export ..."));
    const resolveLocaleBase = (value) => {
      const base = String(value || "").toLowerCase().split("-")[0];
      if (base === "fr") return "fr";
      if (base === "it") return "it";
      return "de";
    };
    const localeBase = resolveLocaleBase(locale || document.documentElement?.getAttribute("lang"));
    const OBSERVATION_FOLDER_BY_LOCALE = {
      de: "4.8 Beobachtungen",
      fr: "4.8 Observations",
      it: "4.8 Osservazioni",
    };
    const TRAINING_FOLDER = "Training";
    const observationsFolder = OBSERVATION_FOLDER_BY_LOCALE[localeBase] || OBSERVATION_FOLDER_BY_LOCALE.de;
    const isObservationReportTag = (value) => /^4\.8(?:\.|$)/.test(String(value || "").trim());

    const makeLabelMap = () => new Map();
    const reportLabelMap = makeLabelMap();
    const observationsLabelMap = makeLabelMap();
    const trainingLabelMap = makeLabelMap();
    const addOptionsToLabelMap = (labelMap, options = []) => {
      options.forEach((opt) => {
        if (!opt) return;
        const value = String(opt.value || opt.label || "").trim();
        const label = String(opt.label || opt.value || "").trim();
        if (!value || !label) return;
        if (!labelMap.has(value)) labelMap.set(value, label);
      });
    };
    addOptionsToLabelMap(reportLabelMap, tagOptions?.report);
    addOptionsToLabelMap(observationsLabelMap, tagOptions?.observations);
    addOptionsToLabelMap(trainingLabelMap, tagOptions?.training);

    const pathMap = new Map();
    const addPhotoToPath = (relativePath, photo) => {
      const cleanPath = String(relativePath || "").trim();
      if (!cleanPath) return;
      if (!pathMap.has(cleanPath)) pathMap.set(cleanPath, []);
      pathMap.get(cleanPath).push(photo);
    };

    const isExportPath = (path) => {
      const parts = String(path || "")
        .split("/")
        .map((part) => part.trim().toLowerCase())
        .filter(Boolean);
      return parts.includes("export");
    };

    photos.forEach((photo) => {
      if (isExportPath(photo?.path)) return;
      const tags = photo?.tags || {};
      const assignedPaths = new Set();

      (tags.report || []).forEach((tag) => {
        const raw = String(tag || "").trim();
        if (!raw || isObservationReportTag(raw)) return;
        const label = reportLabelMap.get(raw) || raw;
        if (!label) return;
        assignedPaths.add(sanitizeFolderName(label));
      });
      (tags.observations || []).forEach((tag) => {
        const raw = String(tag || "").trim();
        if (!raw) return;
        const label = observationsLabelMap.get(raw) || raw;
        if (!label) return;
        assignedPaths.add(`${sanitizeFolderName(observationsFolder)}/${sanitizeFolderName(label)}`);
      });
      (tags.training || []).forEach((tag) => {
        const raw = String(tag || "").trim();
        if (!raw) return;
        const label = trainingLabelMap.get(raw) || raw;
        if (!label) return;
        assignedPaths.add(`${sanitizeFolderName(TRAINING_FOLDER)}/${sanitizeFolderName(label)}`);
      });

      const assessment = photo.assessment;
      const model = window.AutoBerichtPhotoAssessment;
      if (model?.validShape(assessment)) {
        const directory = localeBase === "fr" ? "MSST" : "ASA";
        const parts = [directory, String(assessment.chapterId).padStart(2, "0"), assessment.questionId,
          model.labels(localeBase)[assessment.type]];
        if (assessment.priority != null) parts.push(`P${assessment.priority}`);
        assignedPaths.add(parts.map(sanitizeFolderName).join("/"));
      }
      if (!assignedPaths.size) {
        addPhotoToPath("unsorted", photo);
      } else {
        assignedPaths.forEach((path) => addPhotoToPath(path, photo));
      }
    });

    const { handle: photosHandle, name: photosName } = await findPhotosRoot(projectHandle);
    const { handle: exportHandle, name: exportName } = await findExportRoot(photosHandle);
    const exportRootName = `${photosName}/${exportName}`;

    const uniquePhotos = new Set();
    let total = 0;
    for (const items of pathMap.values()) {
      total += items.length;
      items.forEach((photo) => {
        if (photo?.path) {
          uniquePhotos.add(photo.path);
        } else if (photo?.file?.name) {
          uniquePhotos.add(photo.file.name);
        } else if (photo?.fileHandle?.name) {
          uniquePhotos.add(photo.fileHandle.name);
        }
      });
    }
    let completed = 0;
    const ensureNestedFolder = async (rootHandle, relativePath) => {
      const parts = String(relativePath || "")
        .split("/")
        .map((part) => sanitizeFolderName(part))
        .filter(Boolean);
      if (!parts.length) return rootHandle;
      let current = rootHandle;
      for (const part of parts) {
        current = await current.getDirectoryHandle(part, { create: true });
      }
      return current;
    };

    for (const [relativePath, items] of pathMap.entries()) {
      const tagHandle = await ensureNestedFolder(exportHandle, relativePath);
      for (const photo of items) {
        const file = await getPhotoFile(photo, projectHandle);
        if (!file) continue;
        const rawName = getPhotoFileName(photo);
        const safeName = await ensureUniqueFileName(tagHandle, rawName);
        const target = await tagHandle.getFileHandle(safeName, { create: true });
        const writable = await target.createWritable();
        await writable.write(file);
        await writable.close();
        completed += 1;
        setStatus?.(statusText("status_exporting_photos", "Exporting photos {completed}/{total}", { completed, total }));
      }
    }

    return { count: uniquePhotos.size, copyCount: completed, exportRootName };
  };

  window.AutoBerichtPhotoImport = {
    importRawPhotos,
    exportTaggedPhotos,
  };
})();
