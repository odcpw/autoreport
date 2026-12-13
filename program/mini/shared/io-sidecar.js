(() => {
  const init = (ctx, deps) => {
    const {
      stateHelpers,
      normalizeHelpers,
      seeds,
      renderApi,
      spiderModule,
    } = deps;
    const { state, runtime, debug, setStatus, elements, i18n } = ctx;
    const { t, tf } = i18n;
    const textDecoder = new TextDecoder();
    const textEncoder = new TextEncoder();
    const sidecarStorage = window.AutoBerichtSidecarStorage;
    const zipTools = window.AutoBerichtWordDocxZip || {};
    const reportRows = window.AutoBerichtReportRows || {};
    const unzipAllEntries = zipTools?.unzipAllEntries;
    const buildZipStore = zipTools?.buildZipStore;
    const XML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const XML_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const ACTION_PLAN_TEMPLATE_BY_LOCALE = {
      de: "templates/Vorlage Aktionsplan d.V01.xlsx",
      fr: "templates/Vorlage Aktionsplan f.V01.xlsx",
      it: "templates/Vorlage Aktionsplan i.V01.xlsx",
    };
    const ACTION_PLAN_SHEET_NAMES = {
      de: { plan: "Aktionsplan", report: "Berichtsbasis" },
      fr: { plan: "Plan d'action", report: "Base du rapport" },
      it: { plan: "Piano d'azione", report: "Base del rapporto" },
    };
    const ACTION_PLAN_TEMPLATE_MAX_QUARTERS = 11;
    const ACTION_PLAN_PLAN_QUARTER_START_COL = 9; // J
    const ACTION_PLAN_PLAN_YEAR_ROW = 3;
    const ACTION_PLAN_PLAN_QUARTER_ROW = 4;

    const extractReportProject = (doc) => {
      if (!doc || typeof doc !== "object") return null;
      if (doc.report && doc.report.project && doc.report.project.chapters) return doc.report.project;
      if (doc.chapters) return doc;
      return null;
    };

    const isPlainObject = (value) => (
      !!value
      && typeof value === "object"
      && !Array.isArray(value)
    );

    const reorderChapterRows = (project, chapterId) => {
      if (!project?.chapters) return;
      const chapter = project.chapters.find((item) => item.id === chapterId);
      if (!chapter || !Array.isArray(chapter.meta?.order)) return;
      const rows = (chapter.rows || []).filter((row) => row.kind !== "section");
      const byId = new Map(rows.map((row) => [row.id, row]));
      const ordered = [];
      chapter.meta.order.forEach((id) => {
        const match = byId.get(id);
        if (match) ordered.push(match);
      });
      rows.forEach((row) => {
        if (!ordered.includes(row)) ordered.push(row);
      });
      chapter.rows = ordered;
    };

    const mergeSidecar = (baseDoc, project, spiderData) => {
      // A flat pre-February sidecar carried the photo map and the project at
      // the root; lift PhotoSorter's part into its branch before replacing ours.
      const source = sidecarStorage.wrapLegacyPhotos(baseDoc);
      const merged = source && typeof source === "object" ? structuredClone(source) : {};
      if (!merged.meta) merged.meta = {};
      merged.meta.updatedAt = new Date().toISOString();
      // PhotoSorter may have added evidence since this report tab was loaded.
      // Reconcile that assignment into our draft before replacing the report.
      normalizeHelpers.syncObservationChapterRows?.(project, merged);
      normalizeHelpers.includeNewObservationAssignments?.(project, merged, runtime.sidecarDoc);
      const projectCopy = structuredClone(project);
      reorderChapterRows(projectCopy, "0");
      reorderChapterRows(projectCopy, "4.8");
      merged.report = { project: projectCopy };
      delete merged.chapters;
      // The photos branch belongs to PhotoSorter and is carried through untouched.
      if (spiderData) merged.spider = spiderData;
      return merged;
    };

    const isLibraryFileName = (name) => (
      typeof name === "string"
      && name.startsWith("library_user_")
      && name.endsWith(".json")
      && !/_\d{4}-\d{2}-\d{2}/.test(name)
    );

    const listLibraryFiles = async (dirHandle) => {
      if (!dirHandle?.entries) return [];
      const matches = [];
      for await (const [name, handle] of dirHandle.entries()) {
        if (handle.kind !== "file") continue;
        if (!isLibraryFileName(name)) continue;
        matches.push({ name, handle });
      }
      matches.sort((a, b) => a.name.localeCompare(b.name, "de", { numeric: true }));
      return matches;
    };

    const setLibraryModalVisible = (visible) => {
      if (!elements?.libraryModal) return;
      if (visible) {
        elements.libraryModal.classList.add("is-open");
        elements.libraryModal.setAttribute("aria-hidden", "false");
      } else {
        elements.libraryModal.classList.remove("is-open");
        elements.libraryModal.setAttribute("aria-hidden", "true");
      }
    };

    const pickLibraryFile = async (options) => {
      if (!options?.length) return null;
      if (options.length === 1) return options[0];
      if (!elements?.libraryListEl) return options[0];
      return new Promise((resolve) => {
        elements.libraryListEl.innerHTML = "";
        options.forEach((option) => {
          const button = document.createElement("button");
          button.type = "button";
          button.textContent = option.name;
          button.addEventListener("click", () => {
            setLibraryModalVisible(false);
            resolve(option);
          });
          elements.libraryListEl.appendChild(button);
        });
        setLibraryModalVisible(true);
      });
    };

    const readLibraryFromHandle = async (fileHandle) => {
      const file = await fileHandle.getFile();
      const text = await file.text();
      const data = JSON.parse(text);
      const normalized = typeof seeds.normalizeKnowledgeBaseCompatibility === "function"
        ? seeds.normalizeKnowledgeBaseCompatibility(data)
        : data;
      seeds.validateKnowledgeBase(normalized);
      return normalized;
    };

    const loadLibraryFromProject = async () => {
      if (!runtime.dirHandle) return null;
      const options = await listLibraryFiles(runtime.dirHandle);
      if (!options.length) return null;
      const picked = await pickLibraryFile(options);
      if (!picked) return null;
      try {
        return await readLibraryFromHandle(picked.handle);
      } catch (err) {
        setStatus(tf("status_invalid_library", "Invalid library: {error}", { error: err.message || err }));
        debug.logLine("error", `Invalid library: ${err.message || err}`);
        throw new Error(`Could not load ${picked.name}: ${err.message || err}`);
      }
    };

    const localeMatches = (library, locale) => (
      seeds.resolveLocaleKey(library?.meta?.locale || "") === seeds.resolveLocaleKey(locale)
    );

    const loadLibraryForLocale = async (locale) => {
      if (!runtime.dirHandle) return null;
      const requestedLocale = String(locale || "").trim();
      if (!requestedLocale) return null;
      const expectedName = stateHelpers.getLibraryFileName({
        ...(state.project?.meta || {}),
        locale: requestedLocale,
      });
      const options = await listLibraryFiles(runtime.dirHandle);
      const exact = options.find((option) => option.name === expectedName);
      if (exact) {
        const library = await readLibraryFromHandle(exact.handle);
        if (!localeMatches(library, requestedLocale)) {
          throw new Error(`Library ${exact.name} does not contain locale ${requestedLocale}.`);
        }
        return library;
      }

      const matching = [];
      for (const option of options) {
        try {
          // eslint-disable-next-line no-await-in-loop
          const library = await readLibraryFromHandle(option.handle);
          if (localeMatches(library, requestedLocale)) matching.push({ ...option, library });
        } catch (err) {
          debug.logLine("warn", `Skipping invalid library ${option.name}: ${err.message || err}`);
        }
      }
      if (!matching.length) return null;
      const picked = await pickLibraryFile(matching);
      return picked?.library || null;
    };

    const loadSeedKnowledgeBase = async (locale) => {
      const seedLocale = locale || "de-CH";
      const seedFilename = seeds.getKnowledgeBaseFilename(seedLocale);
      let knowledgeBase = await loadLibraryForLocale(seedLocale);
      if (!knowledgeBase) {
        knowledgeBase = await seeds.readSeedFromProject(runtime.dirHandle, seedFilename);
      }
      if (!knowledgeBase) {
        knowledgeBase = await seeds.readSeedFromHttp(seedFilename);
      }
      if (!knowledgeBase) return null;
      try {
        seeds.validateKnowledgeBase(knowledgeBase);
      } catch (err) {
        setStatus(tf("status_invalid_seed", "Invalid seed: {error}", { error: err.message || err }));
        debug.logLine("error", `Invalid seed: ${err.message || err}`);
        return null;
      }
      return typeof seeds.normalizeKnowledgeBaseCompatibility === "function"
        ? seeds.normalizeKnowledgeBaseCompatibility(knowledgeBase)
        : knowledgeBase;
    };

    const findDirectoryCaseInsensitive = async (parentHandle, name) => {
      if (!parentHandle) return null;
      try {
        return await parentHandle.getDirectoryHandle(name);
      } catch (err) {
        // probe entries case-insensitively
      }
      if (!parentHandle.entries) return null;
      for await (const [entryName, handle] of parentHandle.entries()) {
        if (handle.kind !== "directory") continue;
        if (String(entryName).toLowerCase() === String(name).toLowerCase()) {
          return handle;
        }
      }
      return null;
    };

    const findFileCaseInsensitive = async (parentHandle, name) => {
      if (!parentHandle) return null;
      try {
        return await parentHandle.getFileHandle(name);
      } catch (err) {
        // probe entries case-insensitively
      }
      if (!parentHandle.entries) return null;
      for await (const [entryName, handle] of parentHandle.entries()) {
        if (handle.kind !== "file") continue;
        if (String(entryName).toLowerCase() === String(name).toLowerCase()) {
          return handle;
        }
      }
      return null;
    };

    const parseRelativePath = (value) => {
      const parts = String(value || "")
        .split("/")
        .map((part) => part.trim())
        .filter(Boolean);
      if (!parts.length) throw new Error("Invalid empty path in project template manifest.");
      if (parts.some((part) => part === "." || part === "..")) {
        throw new Error(`Invalid path in project template manifest: ${value}`);
      }
      return parts;
    };

    const loadBundledProjectTemplateManifest = async () => {
      const manifestUrl = new URL("../project-setup.json", window.location.href).toString();
      const response = await fetch(manifestUrl, { cache: "no-store" });
      if (!response.ok) {
        throw new Error(`Bundled project template manifest not found (${response.status}).`);
      }
      const manifest = await response.json();
      if (!manifest || typeof manifest !== "object") {
        throw new Error("Bundled project template manifest is invalid.");
      }
      if (!Array.isArray(manifest.directories) || !Array.isArray(manifest.files)) {
        throw new Error("Bundled project template manifest must define directories and files.");
      }
      return manifest;
    };

    const fetchBundledProjectTemplateBytes = async (relativePath) => {
      const sourceParts = parseRelativePath(relativePath);
      const sourceUrl = new URL(`../${sourceParts.join("/")}`, window.location.href).toString();
      const response = await fetch(sourceUrl, { cache: "no-store" });
      if (!response.ok) {
        throw new Error(`Bundled template file missing (${response.status}): ${sourceParts.join("/")}`);
      }
      return new Uint8Array(await response.arrayBuffer());
    };

    const copyBundledProjectTemplateToFolder = async (projectHandle, ensureDir, options = {}) => {
      const manifest = await loadBundledProjectTemplateManifest();
      const overwrite = options.overwrite === true;

      for (let i = 0; i < manifest.directories.length; i += 1) {
        const dirParts = parseRelativePath(manifest.directories[i]);
        let parent = projectHandle;
        for (let p = 0; p < dirParts.length; p += 1) {
          // eslint-disable-next-line no-await-in-loop
          parent = await ensureDir(parent, dirParts[p]);
        }
      }

      for (let i = 0; i < manifest.files.length; i += 1) {
        const entry = manifest.files[i];
        const sourceRel = String(entry?.source || "").trim();
        const targetRel = String(entry?.target || sourceRel).trim();
        const sourceParts = parseRelativePath(sourceRel);
        const targetParts = parseRelativePath(targetRel);
        const fileName = targetParts[targetParts.length - 1];
        if (!fileName) throw new Error(`Invalid target file path in project template manifest: ${targetRel}`);

        let parent = projectHandle;
        for (let p = 0; p < targetParts.length - 1; p += 1) {
          // eslint-disable-next-line no-await-in-loop
          parent = await ensureDir(parent, targetParts[p]);
        }
        // eslint-disable-next-line no-await-in-loop
        const existingFile = await findFileCaseInsensitive(parent, fileName);
        if (existingFile && !overwrite) continue;
        // eslint-disable-next-line no-await-in-loop
        const bytes = await fetchBundledProjectTemplateBytes(sourceParts.join("/"));
        // eslint-disable-next-line no-await-in-loop
        const fileHandle = existingFile || await parent.getFileHandle(fileName, { create: true });
        // eslint-disable-next-line no-await-in-loop
        const writable = await fileHandle.createWritable();
        // eslint-disable-next-line no-await-in-loop
        await writable.write(bytes);
        // eslint-disable-next-line no-await-in-loop
        await writable.close();
      }
    };

    const ensureProjectScaffold = async (projectHandle) => {
      if (!projectHandle) return;
      const ensureDir = async (parentHandle, name) => {
        const existing = await findDirectoryCaseInsensitive(parentHandle, name);
        if (existing) return existing;
        return parentHandle.getDirectoryHandle(name, { create: true });
      };

      await ensureDir(projectHandle, "inputs");
      await ensureDir(projectHandle, "outputs");
      await ensureDir(projectHandle, "backup");
      await ensureDir(projectHandle, "templates");
      const photosDir = await ensureDir(projectHandle, "photos");
      const rawDir = await ensureDir(photosDir, "raw");
      await ensureDir(rawDir, "pm1");
      await ensureDir(rawDir, "pm2");
      await ensureDir(rawDir, "pm3");
      await ensureDir(photosDir, "resized");
      await ensureDir(photosDir, "videos");
      await ensureDir(photosDir, "export");
      await copyBundledProjectTemplateToFolder(projectHandle, ensureDir, { overwrite: false });
    };

    const loadProjectFromFolder = async () => {
      if (!runtime.dirHandle) return { ok: false, source: "none" };
      if (!sidecarStorage?.readSidecar) {
        throw new Error("Safe sidecar storage module is unavailable.");
      }
      setStatus(tf("status_loading_project_folder", "Loading project folder: {name}", { name: runtime.dirHandle.name }));
      let sidecarDoc = null;
      try {
        sidecarDoc = await sidecarStorage.readSidecar(runtime.dirHandle, { allowMissing: true });
      } catch (err) {
        setStatus(tf("status_project_load_failed", "Project load failed: {error}", { error: err.message || err }));
        debug.logLine("error", `Project load failed: ${err.message || err}`);
        return { ok: false, source: "error", error: err };
      }

      runtime.sidecarDoc = sidecarDoc ? sidecarStorage.wrapLegacyPhotos(sidecarDoc) : sidecarDoc;
      const reportProject = extractReportProject(sidecarDoc);
      if (reportProject) {
        state.project = normalizeHelpers.normalizeProject(structuredClone(reportProject), ctx.i18n.setLocale);
        normalizeHelpers.syncObservationChapterRows(state.project, runtime.sidecarDoc);
        state.spiderOverrides = runtime.sidecarDoc?.spider?.overrides || {};
        runtime.awaitingLocaleBootstrap = false;
        runtime.pendingBootstrapWrite = false;
        renderApi.buildPhotoIndex();
        state.selectedChapterId = window.AutoBerichtAssessmentEditor?.active(state.project)
          ? window.AutoBerichtAssessmentEditor.VIEW_ID : state.project.chapters[0]?.id || "";
        renderApi.render();
        let warning = "";
        try {
          await ensureProjectScaffold(runtime.dirHandle);
        } catch (err) {
          warning = ` Project loaded, but folder setup needs attention: ${err.message || err}`;
          debug.logLine("warn", `Project scaffold failed after sidecar load: ${err.message || err}`);
        }
        setStatus(tf("status_loaded_sidecar", "Loaded project_sidecar.json.{warning}", { warning }).trim());
        debug.logLine("info", "Loaded project_sidecar.json.");
        return { ok: true, source: "sidecar", warning };
      }

      const project = {
        meta: {
          locale: "",
          moderator: "",
          moderatorInitials: "",
          coModerator: "",
          coModeratorInitials: "",
          company: "",
          companyId: "",
          address: "",
          plz: "",
          city: "",
          createdAt: new Date().toISOString(),
        },
        chapters: [],
      };
      state.project = project;
      state.spiderOverrides = runtime.sidecarDoc?.spider?.overrides || {};
      state.selectedChapterId = "__project__";
      runtime.awaitingLocaleBootstrap = true;
      runtime.pendingBootstrapWrite = false;
      renderApi.buildPhotoIndex();
      renderApi.render();
      let warning = "";
      try {
        await ensureProjectScaffold(runtime.dirHandle);
      } catch (err) {
        warning = ` Folder setup needs attention: ${err.message || err}`;
        debug.logLine("warn", `Project scaffold failed for new project: ${err.message || err}`);
      }
      if (runtime.awaitingLocaleBootstrap) {
        setStatus(tf("status_new_project_ready", "New project ready. Choose the report language to load its matching library.{warning}", { warning }));
      }
      debug.logLine("info", "New project opened on Project; waiting for explicit locale bootstrap.");
      return { ok: true, source: "empty", warning };
    };

    const saveSidecar = async () => {
      if (!runtime.dirHandle) return;
      if (runtime.awaitingLocaleBootstrap) {
        throw new Error(t("project_bootstrap_hint", "Select a report language before saving the project."));
      }
      if (!sidecarStorage?.saveSidecar || !sidecarStorage?.enqueue) {
        throw new Error("Safe sidecar storage module is unavailable.");
      }
      return sidecarStorage.enqueue(runtime, async () => {
        let spiderData = null;
        if (spiderModule?.computeSpider) {
          try {
            spiderData = await spiderModule.computeSpider({
              project: state.project,
              overrides: state.spiderOverrides || {},
              dirHandle: runtime.dirHandle,
            });
          } catch (err) {
            debug.logLine("error", `Spider compute failed: ${err.message || err}`);
          }
        }
        const payload = await sidecarStorage.saveSidecar({
          dirHandle: runtime.dirHandle,
          merge: (latest) => mergeSidecar(latest, state.project, spiderData),
        });
        runtime.sidecarDoc = payload;
        runtime.pendingBootstrapWrite = false;
        runtime.awaitingLocaleBootstrap = false;
        // An edit made while this write was in flight has re-armed the timer.
        runtime.hasUnsavedChanges = !!runtime.autosaveTimer;
        return payload;
      });
    };

    const backupSidecar = async () => {
      if (!runtime.dirHandle) return;
      await saveSidecar();
      const payload = runtime.sidecarDoc;
      if (!payload) return;
      const backupDir = await runtime.dirHandle.getDirectoryHandle("backup", { create: true });
      const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
      const filename = `project_sidecar_${timestamp}.json`;
      const handle = await backupDir.getFileHandle(filename, { create: true });
      const writable = await handle.createWritable();
      await writable.write(JSON.stringify(payload, null, 2));
      await writable.close();
      debug.logLine("info", `Auto-backup saved: backup/${filename}`);
    };

    const loadLibraryFile = async () => {
      if (!runtime.dirHandle) return null;
      const filename = stateHelpers.getLibraryFileName(state.project.meta || {});
      try {
        const handle = await runtime.dirHandle.getFileHandle(filename);
        return await readLibraryFromHandle(handle);
      } catch (err) {
        if (err?.name === "NotFoundError") return null;
        throw new Error(`Could not load ${filename}: ${err.message || err}`);
      }
    };

    const writeJsonFileVerified = async (dirHandle, filename, value) => {
      const serialized = JSON.stringify(value, null, 2);
      const handle = await dirHandle.getFileHandle(filename, { create: true });
      const writable = await handle.createWritable();
      await writable.write(serialized);
      await writable.close();
      const saved = JSON.parse(await (await handle.getFile()).text());
      if (JSON.stringify(saved) !== JSON.stringify(value)) {
        throw new Error(`Saved library verification failed for ${filename}.`);
      }
      return handle;
    };

    const saveLibraryFile = async (library, timestampSuffix) => {
      if (!runtime.dirHandle) return;
      const filename = stateHelpers.getLibraryFileName(state.project.meta || {});
      await writeJsonFileVerified(runtime.dirHandle, filename, library);
      if (!timestampSuffix) return;
      const archiveName = filename.replace(/\.json$/i, "");
      await writeJsonFileVerified(runtime.dirHandle, `${archiveName}_${timestampSuffix}.json`, library);
    };

    const normalizeTagOption = (tag) => {
      if (typeof tag === "string") {
        const value = String(tag || "").trim();
        if (!value) return null;
        return { value, label: value };
      }
      if (!isPlainObject(tag)) return null;
      const value = String(tag.value || tag.label || "").trim();
      if (!value) return null;
      const label = String(tag.label || value).trim() || value;
      return { value, label };
    };

    const isObservationReportTag = (value) => /^4\.8(?:\.|$)/.test(String(value || "").trim());

    const sortTagOptionsAlpha = (tags, locale = "de") => (
      tags
        .map(normalizeTagOption)
        .filter(Boolean)
        .sort((a, b) => String(a.label || a.value || "")
          .localeCompare(String(b.label || b.value || ""), locale, { numeric: true }))
    );

    const toFlatText = (value) => stateHelpers.toText(value).replace(/\r\n/g, "\n");

    const normalizeObservationLibraryEntry = (entry) => {
      const helper = normalizeHelpers?.normalizeObservationTagOption;
      const option = typeof helper === "function"
        ? helper(entry)
        : normalizeTagOption(entry);
      if (!option) return null;
      return {
        value: option.value,
        label: option.label,
        finding: toFlatText(entry?.finding || ""),
        recommendation: toFlatText(entry?.recommendation || ""),
      };
    };

    const buildObservationLibraryMap = (entries = []) => {
      const map = new Map();
      (entries || []).forEach((entry) => {
        const normalized = normalizeObservationLibraryEntry(entry);
        if (!normalized || map.has(normalized.value)) return;
        map.set(normalized.value, normalized);
        if (!map.has(normalized.label)) map.set(normalized.label, normalized);
      });
      return map;
    };

    const getLocaleBase = (locale) => {
      const base = String(locale || "").toLowerCase().split("-")[0];
      return ["de", "fr", "it"].includes(base) ? base : "de";
    };

    const toFileSafeSlug = (value, fallback = "Company") => {
      const raw = String(value || "").trim();
      const hyphenated = raw.replace(/\s+/g, "-");
      const cleaned = hyphenated
        .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "-")
        .replace(/-+/g, "-")
        .replace(/^[.\-\s]+|[.\-\s]+$/g, "");
      return cleaned || fallback;
    };

    const getNestedDirectory = async (parentHandle, parts, options = {}) => {
      let current = parentHandle;
      const list = Array.isArray(parts) ? parts : String(parts || "").split("/").filter(Boolean);
      for (let i = 0; i < list.length; i += 1) {
        const name = String(list[i] || "").trim();
        if (!name) continue;
        // eslint-disable-next-line no-await-in-loop
        current = options.create
          ? await current.getDirectoryHandle(name, { create: true })
          : await current.getDirectoryHandle(name);
      }
      return current;
    };

    const getFileHandleFromPath = async (projectHandle, relativePath) => {
      const parts = String(relativePath || "").split("/").map((part) => part.trim()).filter(Boolean);
      if (!parts.length) return null;
      let dir = projectHandle;
      for (let i = 0; i < parts.length - 1; i += 1) {
        // eslint-disable-next-line no-await-in-loop
        dir = await findDirectoryCaseInsensitive(dir, parts[i]);
        if (!dir) return null;
      }
      const fileName = parts[parts.length - 1];
      try {
        return await dir.getFileHandle(fileName);
      } catch (err) {
        if (dir?.entries) {
          for await (const [name, handle] of dir.entries()) {
            if (handle.kind !== "file") continue;
            if (name.toLowerCase() === fileName.toLowerCase()) return handle;
          }
        }
        if (err?.name === "NotFoundError") return null;
        throw err;
      }
    };

    const readProjectBinaryFile = async (projectHandle, relativePath) => {
      const handle = await getFileHandleFromPath(projectHandle, relativePath);
      if (!handle) return null;
      return handle.getFile();
    };

    const announceTemplateStatus = (message) => {
      setStatus(message);
      debug.logLine("info", message);
    };

    const resolveProjectOrBundledTemplateFile = async (projectHandle, relativePath, label, mimeType) => {
      const projectFile = await readProjectBinaryFile(projectHandle, relativePath);
      if (projectFile) {
        announceTemplateStatus(`${label}: using project template ${relativePath}`);
        return projectFile;
      }

      announceTemplateStatus(`${label}: project template missing, trying bundled template ${relativePath}`);
      let bundledBytes;
      try {
        bundledBytes = await fetchBundledProjectTemplateBytes(relativePath);
      } catch (err) {
        throw new Error(`Missing ${label.toLowerCase()} template: ${relativePath}`);
      }

      try {
        const pathParts = parseRelativePath(relativePath);
        const fileName = pathParts[pathParts.length - 1];
        const parent = await getNestedDirectory(projectHandle, pathParts.slice(0, -1), { create: true });
        await writeBinaryFile(parent, fileName, bundledBytes);
        const copiedFile = await readProjectBinaryFile(projectHandle, relativePath);
        if (copiedFile) {
          announceTemplateStatus(`${label}: copied bundled template to project templates and using it`);
          return copiedFile;
        }
      } catch (err) {
        announceTemplateStatus(`${label}: bundled template copy failed (${err.message || err}); using bundled template for this run`);
      }

      announceTemplateStatus(`${label}: using bundled template for this run`);
      return new Blob([bundledBytes], { type: mimeType });
    };

    const isLikelyLockedFileError = (err) => {
      const errorName = String(err?.name || "");
      if (errorName === "NoModificationAllowedError") return true;
      const message = String(err?.message || err || "").toLowerCase();
      return [
        "used by another process",
        "being used by another process",
        "cannot access the file",
        "currently in use",
        "file is locked",
        "resource busy",
      ].some((fragment) => message.includes(fragment));
    };

    const writeBinaryFile = async (dirHandle, name, data, label = name) => {
      try {
        const handle = await dirHandle.getFileHandle(name, { create: true });
        const writable = await handle.createWritable();
        await writable.write(data);
        await writable.close();
        return handle;
      } catch (err) {
        if (isLikelyLockedFileError(err)) {
          throw new Error(`Could not write '${label}'. Close the file if it is open in Excel, then try again.`);
        }
        throw err;
      }
    };

    const getOutputsDirectory = async (projectHandle) => {
      try {
        return await getNestedDirectory(projectHandle, ["outputs"], { create: false });
      } catch (err) {
        return getNestedDirectory(projectHandle, ["outputs"], { create: true });
      }
    };

    const normalizeZipPartName = (value) => String(value || "").replace(/^\/+/, "");

    const resolveZipPartTarget = (baseDir, target) => {
      const normalizedBase = `${normalizeZipPartName(baseDir).replace(/\/?$/, "/")}`;
      const resolved = new URL(String(target || ""), `https://zip.invalid/${normalizedBase}`).pathname;
      return normalizeZipPartName(resolved);
    };

    const getEntryText = (map, name) => {
      const entry = map.get(normalizeZipPartName(name));
      return entry ? textDecoder.decode(entry.data) : "";
    };

    const setEntryText = (map, name, xml) => {
      const key = normalizeZipPartName(name);
      map.set(key, {
        name: key,
        data: textEncoder.encode(xml),
        flags: map.get(key)?.flags || 0,
      });
    };

    const parseXml = (xml, label) => {
      const doc = new DOMParser().parseFromString(String(xml || ""), "application/xml");
      if (doc.getElementsByTagName("parsererror").length) {
        throw new Error(`Invalid XML in ${label}.`);
      }
      return doc;
    };

    const serializeXml = (doc) => new XMLSerializer().serializeToString(doc);

    const ensureWorkbookNamespaceAliases = (xml) => {
      const source = String(xml || "");
      if (!source.includes("<workbook")) return source;
      const ignorableMatch = source.match(/\bmc:Ignorable="([^"]+)"/);
      if (!ignorableMatch) return source;
      const ignorable = new Set(
        String(ignorableMatch[1] || "")
          .split(/\s+/)
          .map((item) => item.trim())
          .filter(Boolean),
      );
      const aliasMap = {
        x15: "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
        xr6: "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6",
        xr10: "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
      };
      const missing = Object.entries(aliasMap)
        .filter(([alias]) => ignorable.has(alias) && !source.includes(`xmlns:${alias}=`))
        .map(([alias, uri]) => ` xmlns:${alias}="${uri}"`)
        .join("");
      if (!missing) return source;
      return source.replace("<workbook", `<workbook${missing}`);
    };

    const ensureWorksheetNamespaceAliases = (xml) => {
      const source = String(xml || "");
      if (!source.includes("<worksheet")) return source;
      const ignorableMatch = source.match(/\bmc:Ignorable="([^"]+)"/);
      if (!ignorableMatch) return source;
      const ignorable = new Set(
        String(ignorableMatch[1] || "")
          .split(/\s+/)
          .map((item) => item.trim())
          .filter(Boolean),
      );
      const aliasMap = {
        x14ac: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
        xr: "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
        xr2: "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
        xr3: "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
      };
      const missing = Object.entries(aliasMap)
        .filter(([alias]) => ignorable.has(alias) && !source.includes(`xmlns:${alias}=`))
        .map(([alias, uri]) => ` xmlns:${alias}="${uri}"`)
        .join("");
      if (!missing) return source;
      return source.replace("<worksheet", `<worksheet${missing}`);
    };

    const getChildElements = (node, localName) => Array.from(node?.getElementsByTagNameNS?.("*", localName) || []);

    const getFirstChild = (node, localName) => getChildElements(node, localName)[0] || null;

    const getAttributeByLocalName = (node, localName) => {
      if (!node?.attributes) return "";
      const attr = Array.from(node.attributes).find((item) => item.localName === localName);
      return attr ? attr.value : "";
    };

    const colLetterToIndex = (value) => {
      let out = 0;
      const input = String(value || "").trim().toUpperCase();
      for (let i = 0; i < input.length; i += 1) {
        out = (out * 26) + (input.charCodeAt(i) - 64);
      }
      return out - 1;
    };

    const indexToColLetter = (index) => {
      let n = Number(index);
      if (!Number.isFinite(n) || n < 0) return "A";
      let out = "";
      while (n >= 0) {
        out = String.fromCharCode((n % 26) + 65) + out;
        n = Math.floor(n / 26) - 1;
      }
      return out;
    };

    const parseCellRef = (ref) => {
      const match = String(ref || "").match(/^([A-Z]+)(\d+)$/i);
      if (!match) return null;
      return {
        col: colLetterToIndex(match[1]),
        row: Number(match[2]),
      };
    };

    const compareCellRefs = (a, b) => {
      const cellA = parseCellRef(a);
      const cellB = parseCellRef(b);
      if (!cellA || !cellB) return String(a || "").localeCompare(String(b || ""));
      if (cellA.row !== cellB.row) return cellA.row - cellB.row;
      return cellA.col - cellB.col;
    };

    const ensureSheetRow = (sheetDoc, rowNumber) => {
      const sheetData = getFirstChild(sheetDoc.documentElement, "sheetData");
      if (!sheetData) throw new Error("Worksheet is missing sheetData.");
      const rows = Array.from(sheetData.getElementsByTagNameNS("*", "row"));
      const existing = rows.find((row) => Number(row.getAttribute("r")) === Number(rowNumber));
      if (existing) return existing;
      const row = sheetDoc.createElementNS(XML_NS, "row");
      row.setAttribute("r", String(rowNumber));
      const insertBefore = rows.find((item) => Number(item.getAttribute("r")) > Number(rowNumber));
      if (insertBefore) {
        sheetData.insertBefore(row, insertBefore);
      } else {
        sheetData.appendChild(row);
      }
      return row;
    };

    const ensureSheetCell = (sheetDoc, rowNumber, colLetter) => {
      const ref = `${String(colLetter || "").toUpperCase()}${Number(rowNumber)}`;
      const row = ensureSheetRow(sheetDoc, rowNumber);
      const cells = Array.from(row.getElementsByTagNameNS("*", "c"));
      const existing = cells.find((cell) => String(cell.getAttribute("r") || "").toUpperCase() === ref);
      if (existing) return existing;
      const cell = sheetDoc.createElementNS(XML_NS, "c");
      cell.setAttribute("r", ref);
      const insertBefore = cells.find((item) => compareCellRefs(item.getAttribute("r"), ref) > 0);
      if (insertBefore) {
        row.insertBefore(cell, insertBefore);
      } else {
        row.appendChild(cell);
      }
      return cell;
    };

    const setInlineStringCellValue = (sheetDoc, rowNumber, colLetter, value) => {
      const cell = ensureSheetCell(sheetDoc, rowNumber, colLetter);
      Array.from(cell.childNodes).forEach((child) => cell.removeChild(child));
      cell.setAttribute("t", "inlineStr");
      const is = sheetDoc.createElementNS(XML_NS, "is");
      const text = sheetDoc.createElementNS(XML_NS, "t");
      text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      text.textContent = String(value == null ? "" : value);
      is.appendChild(text);
      cell.appendChild(is);
      return cell;
    };

    const setFormulaCellValue = (sheetDoc, rowNumber, colLetter, formula, styleId = "") => {
      const cell = ensureSheetCell(sheetDoc, rowNumber, colLetter);
      Array.from(cell.childNodes).forEach((child) => cell.removeChild(child));
      cell.removeAttribute("t");
      if (styleId) {
        cell.setAttribute("s", styleId);
      }
      const formulaEl = sheetDoc.createElementNS(XML_NS, "f");
      formulaEl.textContent = String(formula || "");
      cell.appendChild(formulaEl);
      const valueEl = sheetDoc.createElementNS(XML_NS, "v");
      valueEl.textContent = "";
      cell.appendChild(valueEl);
      return cell;
    };

    const replaceCellRowNumber = (ref, rowNumber) => {
      const parsed = parseCellRef(ref);
      if (!parsed) return String(ref || "");
      return `${indexToColLetter(parsed.col)}${Number(rowNumber)}`;
    };

    const rewriteRowNumber = (rowEl, rowNumber) => {
      rowEl.setAttribute("r", String(rowNumber));
      Array.from(rowEl.getElementsByTagNameNS("*", "c")).forEach((cell) => {
        const currentRef = String(cell.getAttribute("r") || "");
        if (currentRef) {
          cell.setAttribute("r", replaceCellRowNumber(currentRef, rowNumber));
        }
      });
      return rowEl;
    };

    const cloneSheetRow = (rowEl, rowNumber) => {
      if (!rowEl) return null;
      const clone = rowEl.cloneNode(true);
      return rewriteRowNumber(clone, rowNumber);
    };

    const getSheetDataNode = (sheetDoc) => {
      const sheetData = getFirstChild(sheetDoc.documentElement, "sheetData");
      if (!sheetData) throw new Error("Worksheet is missing sheetData.");
      return sheetData;
    };

    const getSheetRows = (sheetDoc) => Array.from(getSheetDataNode(sheetDoc).getElementsByTagNameNS("*", "row"));

    const insertSheetRowSorted = (sheetDoc, rowEl) => {
      const sheetData = getSheetDataNode(sheetDoc);
      const rowNumber = Number(rowEl?.getAttribute("r"));
      const insertBefore = getSheetRows(sheetDoc)
        .find((item) => Number(item.getAttribute("r")) > rowNumber);
      if (insertBefore) {
        sheetData.insertBefore(rowEl, insertBefore);
      } else {
        sheetData.appendChild(rowEl);
      }
      return rowEl;
    };

    const rebuildReportRows = (sheetDoc, firstDataRow, currentLastDataRow, targetLastDataRow) => {
      const sheetData = getSheetDataNode(sheetDoc);
      const currentLast = Number(currentLastDataRow);
      const targetLast = Number(targetLastDataRow);
      if (!Number.isFinite(currentLast) || !Number.isFinite(targetLast)) {
        throw new Error("Invalid report table bounds.");
      }

      const rows = getSheetRows(sheetDoc);
      const templateRows = rows
        .filter((row) => {
          const rowNo = Number(row.getAttribute("r"));
          return rowNo >= Number(firstDataRow) && rowNo <= currentLast;
        })
        .sort((a, b) => Number(a.getAttribute("r")) - Number(b.getAttribute("r")));
      if (!templateRows.length) {
        throw new Error(`Template worksheet is missing data row ${firstDataRow}.`);
      }

      const genericTemplates = templateRows.length > 1 ? templateRows.slice(0, -1) : templateRows;
      const finalTemplate = templateRows[templateRows.length - 1];
      const delta = targetLast - currentLast;
      const trailingRows = rows
        .filter((row) => Number(row.getAttribute("r")) > currentLast)
        .sort((a, b) => Number(a.getAttribute("r")) - Number(b.getAttribute("r")))
        .map((row) => cloneSheetRow(row, Number(row.getAttribute("r")) + delta))
        .filter(Boolean);

      getSheetRows(sheetDoc).forEach((row) => {
        if (Number(row.getAttribute("r")) >= Number(firstDataRow)) {
          sheetData.removeChild(row);
        }
      });

      for (let rowNo = Number(firstDataRow); rowNo <= targetLast; rowNo += 1) {
        const offset = rowNo - Number(firstDataRow);
        const templateRow = rowNo === targetLast
          ? finalTemplate
          : genericTemplates[Math.min(offset, genericTemplates.length - 1)];
        const clone = cloneSheetRow(templateRow, rowNo);
        if (!clone) continue;
        insertSheetRowSorted(sheetDoc, clone);
      }

      trailingRows.forEach((row) => {
        insertSheetRowSorted(sheetDoc, row);
      });
    };

    const updateSheetDimension = (sheetDoc, ref) => {
      let dimension = getFirstChild(sheetDoc.documentElement, "dimension");
      if (!dimension) {
        dimension = sheetDoc.createElementNS(XML_NS, "dimension");
        sheetDoc.documentElement.insertBefore(dimension, sheetDoc.documentElement.firstChild);
      }
      dimension.setAttribute("ref", String(ref || "A1"));
    };

    const updateIgnoredErrorsRange = (sheetDoc, sqref) => {
      const worksheet = sheetDoc.documentElement;
      let ignoredErrors = getFirstChild(worksheet, "ignoredErrors");
      if (!sqref) {
        if (ignoredErrors?.parentNode === worksheet) {
          worksheet.removeChild(ignoredErrors);
        }
        return;
      }
      if (!ignoredErrors) {
        ignoredErrors = sheetDoc.createElementNS(XML_NS, "ignoredErrors");
        const tableParts = getFirstChild(worksheet, "tableParts");
        const beforeNode = tableParts || null;
        worksheet.insertBefore(ignoredErrors, beforeNode);
      }
      Array.from(ignoredErrors.childNodes || []).forEach((child) => {
        ignoredErrors.removeChild(child);
      });
      const ignoredError = sheetDoc.createElementNS(XML_NS, "ignoredError");
      ignoredError.setAttribute("sqref", String(sqref));
      ignoredError.setAttribute("numberStoredAsText", "1");
      ignoredErrors.appendChild(ignoredError);
    };

    const resolveSheetParts = (templateMap) => {
      const workbookDoc = parseXml(getEntryText(templateMap, "xl/workbook.xml"), "xl/workbook.xml");
      const relsDoc = parseXml(getEntryText(templateMap, "xl/_rels/workbook.xml.rels"), "xl/_rels/workbook.xml.rels");
      const relMap = new Map(
        getChildElements(relsDoc.documentElement, "Relationship").map((rel) => [
          rel.getAttribute("Id"),
          resolveZipPartTarget("xl/", getAttributeByLocalName(rel, "Target")),
        ]),
      );
      const out = new Map();
      const sheetsNode = getFirstChild(workbookDoc.documentElement, "sheets");
      const sheets = sheetsNode ? Array.from(sheetsNode.children) : [];
      sheets.forEach((sheet) => {
        if (sheet.localName !== "sheet") return;
        const name = sheet.getAttribute("name");
        const relId = Array.from(sheet.attributes).find((attr) => attr.localName === "id")?.value || "";
        const part = relMap.get(relId);
        if (name && part) out.set(name, part);
      });
      return out;
    };

    const relsPartNameForPart = (partName) => {
      const normalized = normalizeZipPartName(partName);
      const parts = normalized.split("/").filter(Boolean);
      const file = parts.pop() || "";
      const dir = parts.join("/");
      return dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`;
    };

    const resolveWorksheetTablePart = (templateMap, sheetPart) => {
      const sheetDoc = parseXml(getEntryText(templateMap, sheetPart), sheetPart);
      const tablePartsNode = getFirstChild(sheetDoc.documentElement, "tableParts");
      const tablePartNode = getChildElements(tablePartsNode, "tablePart")[0];
      const relId = getAttributeByLocalName(tablePartNode, "id");
      if (!relId) return "";
      const relsPart = relsPartNameForPart(sheetPart);
      if (!templateMap.has(relsPart)) return "";
      const relsDoc = parseXml(getEntryText(templateMap, relsPart), relsPart);
      const relNode = getChildElements(relsDoc.documentElement, "Relationship")
        .find((rel) => rel.getAttribute("Id") === relId);
      if (!relNode) return "";
      const baseDir = `${normalizeZipPartName(sheetPart).split("/").slice(0, -1).join("/")}/`;
      return resolveZipPartTarget(baseDir, getAttributeByLocalName(relNode, "Target"));
    };

    const parseRangeRef = (ref) => {
      const raw = String(ref || "").trim();
      if (!raw) return null;
      const [startRef, endRef = startRef] = raw.split(":");
      const start = parseCellRef(startRef);
      const end = parseCellRef(endRef);
      if (!start || !end) return null;
      return { start, end };
    };

    const getMaxSheetRowNumber = (sheetDoc) => (
      getSheetRows(sheetDoc).reduce((max, row) => {
        const rowNo = Number(row.getAttribute("r"));
        return Number.isFinite(rowNo) ? Math.max(max, rowNo) : max;
      }, 1)
    );

    const toAbsoluteRangeRef = (range) => {
      const parsed = typeof range === "string" ? parseRangeRef(range) : range;
      if (!parsed) return "";
      const start = `$${indexToColLetter(parsed.start.col)}$${parsed.start.row}`;
      const end = `$${indexToColLetter(parsed.end.col)}$${parsed.end.row}`;
      return start === end ? start : `${start}:${end}`;
    };

    const quoteSheetRangeRef = (sheetName, range) => (
      `'${String(sheetName || "").replace(/'/g, "''")}'!${toAbsoluteRangeRef(range)}`
    );

    const quarterWindowFromDate = (date = new Date(), fixedLength) => {
      const currentQuarter = Math.floor(date.getMonth() / 3) + 1;
      let year = date.getFullYear();
      let quarter = currentQuarter + 1;
      if (quarter === 5) {
        quarter = 1;
        year += 1;
      }
      const total = fixedLength ?? (Math.max(0, 4 - currentQuarter) + 8);
      const out = [];
      for (let i = 0; i < total; i += 1) {
        out.push({ year, quarter });
        quarter += 1;
        if (quarter === 5) {
          quarter = 1;
          year += 1;
        }
      }
      return out;
    };

    const actionPlanOutputStem = (locale) => {
      const base = getLocaleBase(locale);
      if (base === "fr") return "Plan-Action-Securite-Integree";
      if (base === "it") return "Piano-Azione-Sicurezza-Integrata";
      return "Aktionsplan-Integrierte-Sicherheit";
    };

    const resolveActionPlanTemplatePath = (locale) => {
      const base = getLocaleBase(locale);
      return ACTION_PLAN_TEMPLATE_BY_LOCALE[base] || ACTION_PLAN_TEMPLATE_BY_LOCALE.de;
    };

    const resolveActionPlanSheetNames = (locale) => {
      const base = getLocaleBase(locale);
      return ACTION_PLAN_SHEET_NAMES[base] || ACTION_PLAN_SHEET_NAMES.de;
    };

    const actionPlanV2Labels = {
      de: {
        headers: ["Code", "Vereinbarte Massnahme", "Erfolgskriterium", "Bezug / Beleg", "Verantwortlich", "Wirkung prüfen am", "Umsetzen bis", "Status", "Priorität"],
        summary: "Pro vereinbarter Massnahme ist eine Zeile ausgefüllt. In der Berichtsbasis steht der Bezug zur Selbstbeurteilung.",
        instructions: ["Im Aktionsplan stehen die im Projekt vereinbarten Massnahmen.", "Prüfen Sie Zuständigkeiten, Termine und Erfolgskriterien mit den Beteiligten.", "Ergänzen Sie den Umsetzungsstand in der Spalte Status und bei Bedarf in der Quartalsplanung.", "Der Code verbindet jede Massnahme mit ihrer Zeile in der Berichtsbasis."],
        horizon: "Planungshorizont", decision: "Vereinbart", empty: "Erfassen Sie zuerst eine vereinbarte Massnahme im Aktionsplan.",
      },
      fr: {
        headers: ["Code", "Mesure convenue", "Critère de réussite", "Référence / justificatif", "Responsable", "Vérifier l’effet le", "À réaliser d’ici au", "Statut", "Priorité"],
        summary: "Chaque mesure convenue occupe une ligne. La base du rapport indique son lien avec l’autoévaluation.",
        instructions: ["Le plan d’action réunit les mesures convenues dans le projet.", "Vérifiez avec les personnes concernées les responsabilités, les échéances et les critères de réussite.", "Indiquez l’avancement dans la colonne Statut et, si nécessaire, dans la planification trimestrielle.", "Le code relie chaque mesure à sa ligne dans la base du rapport."],
        horizon: "Horizon de planification", decision: "Convenue", empty: "Saisissez d’abord une mesure convenue dans le plan d’action.",
      },
      it: {
        headers: ["Codice", "Misura concordata", "Criterio di riuscita", "Riferimento / prova", "Responsabile", "Verificare l’efficacia il", "Attuare entro il", "Stato", "Priorità"],
        summary: "Ogni riga corrisponde a una misura concordata. La base del rapporto indica il legame con l’autovalutazione.",
        instructions: ["Il piano d’azione riunisce le misure concordate nel progetto.", "Verificate con le persone coinvolte responsabilità, scadenze e criteri di riuscita.", "Indicate l’avanzamento nella colonna Stato e, se necessario, nella pianificazione trimestrale.", "Il codice collega ogni misura alla relativa riga della base del rapporto."],
        horizon: "Orizzonte di pianificazione", decision: "Concordata", empty: "Inserite prima una misura concordata nel piano d’azione.",
      },
    };

    const buildAgreedActionRows = (project) => {
      const actions = window.AutoBerichtReportV2.agreedActions(project.asaV2);
      const { chapters = [], questions = [] } = project.asaV2;
      return actions.map((action) => {
        const chapter = chapters.find((item) => String(item.id) === String(action.chapter));
        const question = questions.find((item) => item.id === action.questionId);
        const reference = [action.questionId, action.evidence].filter(Boolean).join("\n");
        return {
          reportRef: action.questionId || "",
          chapter: chapter ? [chapter.id, chapter.title].join(" · ") : action.chapter,
          theme: question?.text || "", finding: action.evidence || "",
          recommendation: action.text, priority: action.priority,
          code: action.measureId || action.id, reference,
          verification: action.verification, checkDate: action.verificationDate,
          owner: action.owner, due: action.due,
        };
      });
    };

    const buildActionPlanReportRows = () => {
      const locale = String(state.project?.meta?.locale || "de-CH");
      const compareIds = typeof stateHelpers.compareIdSegments === "function"
        ? stateHelpers.compareIdSegments
        : ((a, b) => String(a || "").localeCompare(String(b || ""), "de", { numeric: true }));
      const chapters = [...(state.project?.chapters || [])].sort((a, b) => compareIds(a?.id, b?.id));
      const formatChapterLabel = typeof stateHelpers.formatChapterLabel === "function"
        ? stateHelpers.formatChapterLabel
        : (chapter) => String(chapter?.id || "");
      const out = [];

      chapters.forEach((chapter) => {
        const chapterId = String(chapter?.id || "").trim();
        if (!chapterId || chapterId === "0") return;
        const entries = typeof reportRows.buildChapterRows === "function"
          ? reportRows.buildChapterRows(chapter, { toText: stateHelpers.toText })
          : [];
        let currentSection = "";
        entries.forEach((entry) => {
          if (entry?.kind === "section") {
            currentSection = String(entry.title || "").trim();
            return;
          }
          if (entry?.kind !== "finding") return;
          out.push({
            reportRef: String(entry.id || "").trim(),
            chapter: formatChapterLabel(chapter, locale),
            theme: chapterId === "4.8"
              ? String(entry.title || currentSection || "").trim()
              : String(currentSection || "").trim(),
            finding: String(entry.finding || ""),
            recommendation: String(entry.recommendation || ""),
            priority: String(entry.priority || ""),
          });
        });
      });

      return out;
    };

    const updateQuarterHeaderMerges = (sheetDoc, quarterWindow) => {
      const mergesNode = getFirstChild(sheetDoc.documentElement, "mergeCells");
      if (!mergesNode) return;
      const quarterStart = ACTION_PLAN_PLAN_QUARTER_START_COL;
      const quarterEnd = ACTION_PLAN_PLAN_QUARTER_START_COL + ACTION_PLAN_TEMPLATE_MAX_QUARTERS - 1;
      Array.from(mergesNode.getElementsByTagNameNS("*", "mergeCell")).forEach((mergeCell) => {
        const ref = String(mergeCell.getAttribute("ref") || "");
        const parts = ref.split(":");
        const start = parseCellRef(parts[0]);
        const end = parseCellRef(parts[1] || parts[0]);
        if (!start || !end) return;
        const isQuarterYearMerge = start.row === ACTION_PLAN_PLAN_YEAR_ROW
          && end.row === ACTION_PLAN_PLAN_YEAR_ROW
          && start.col >= quarterStart
          && end.col <= quarterEnd;
        if (isQuarterYearMerge) mergesNode.removeChild(mergeCell);
      });

      let previousYear = null;
      let previousStart = 0;
      const groups = [];
      quarterWindow.forEach((item, index) => {
        if (previousYear == null) {
          previousYear = item.year;
          previousStart = index;
          return;
        }
        if (item.year !== previousYear) {
          groups.push({ year: previousYear, start: previousStart, end: index - 1 });
          previousYear = item.year;
          previousStart = index;
        }
      });
      if (previousYear != null) {
        groups.push({ year: previousYear, start: previousStart, end: quarterWindow.length - 1 });
      }

      groups.forEach((group) => {
        if (group.end <= group.start) return;
        const mergeCell = sheetDoc.createElementNS(XML_NS, "mergeCell");
        mergeCell.setAttribute(
          "ref",
          `${indexToColLetter(quarterStart + group.start)}${ACTION_PLAN_PLAN_YEAR_ROW}:${indexToColLetter(quarterStart + group.end)}${ACTION_PLAN_PLAN_YEAR_ROW}`,
        );
        mergesNode.appendChild(mergeCell);
      });
      mergesNode.setAttribute("count", String(mergesNode.getElementsByTagNameNS("*", "mergeCell").length));
    };

    const updateActionPlanTableHeaders = (templateMap, tablePart, quarterWindow) => {
      if (!tablePart || !templateMap.has(tablePart)) return;
      const tableDoc = parseXml(getEntryText(templateMap, tablePart), tablePart);
      const tableColumns = getFirstChild(tableDoc.documentElement, "tableColumns");
      if (!tableColumns) return;
      const cols = getChildElements(tableColumns, "tableColumn");
      for (let i = 0; i < ACTION_PLAN_TEMPLATE_MAX_QUARTERS; i += 1) {
        const col = cols[9 + i];
        if (!col) continue;
        const item = quarterWindow[i];
        col.setAttribute("name", item ? `${item.year}-Q${item.quarter}` : "");
      }
      setEntryText(templateMap, tablePart, serializeXml(tableDoc));
    };

    const updateWorkbookFilterRanges = (templateMap, refsBySheetName) => {
      const workbookPart = "xl/workbook.xml";
      if (!templateMap.has(workbookPart)) return;
      const workbookDoc = parseXml(getEntryText(templateMap, workbookPart), workbookPart);
      let definedNames = getFirstChild(workbookDoc.documentElement, "definedNames");
      if (!definedNames) {
        definedNames = workbookDoc.createElementNS(XML_NS, "definedNames");
        workbookDoc.documentElement.appendChild(definedNames);
      }
      const filterNames = getChildElements(definedNames, "definedName")
        .filter((node) => node.getAttribute("name") === "_xlnm._FilterDatabase");
      const sheetList = Array.from(getChildElements(getFirstChild(workbookDoc.documentElement, "sheets"), "sheet"));
      Object.entries(refsBySheetName || {}).forEach(([sheetName, ref]) => {
        if (!sheetName || !ref) return;
        const sheetIndex = sheetList.findIndex((sheet) => sheet.getAttribute("name") === sheetName);
        if (sheetIndex < 0) return;
        let targetNode = filterNames.find((node) => Number(node.getAttribute("localSheetId")) === sheetIndex);
        if (!targetNode) {
          targetNode = workbookDoc.createElementNS(XML_NS, "definedName");
          targetNode.setAttribute("name", "_xlnm._FilterDatabase");
          targetNode.setAttribute("localSheetId", String(sheetIndex));
          targetNode.setAttribute("hidden", "1");
          definedNames.appendChild(targetNode);
          filterNames.push(targetNode);
        }
        targetNode.textContent = quoteSheetRangeRef(sheetName, ref);
      });
      setEntryText(templateMap, workbookPart, ensureWorkbookNamespaceAliases(serializeXml(workbookDoc)));
    };

    const removeCalcChain = (templateMap) => {
      const calcChainPart = "xl/calcChain.xml";
      templateMap.delete(calcChainPart);

      const workbookRelsPart = "xl/_rels/workbook.xml.rels";
      if (templateMap.has(workbookRelsPart)) {
        const relsDoc = parseXml(getEntryText(templateMap, workbookRelsPart), workbookRelsPart);
        const root = relsDoc.documentElement;
        Array.from(root.childNodes || []).forEach((node) => {
          if (node.nodeType !== 1) return;
          const type = node.getAttribute("Type") || "";
          const target = node.getAttribute("Target") || "";
          if (type.endsWith("/calcChain") || target === "calcChain.xml") {
            root.removeChild(node);
          }
        });
        setEntryText(templateMap, workbookRelsPart, serializeXml(relsDoc));
      }

      const contentTypesPart = "[Content_Types].xml";
      if (templateMap.has(contentTypesPart)) {
        const contentTypesDoc = parseXml(getEntryText(templateMap, contentTypesPart), contentTypesPart);
        const root = contentTypesDoc.documentElement;
        Array.from(root.childNodes || []).forEach((node) => {
          if (node.nodeType !== 1) return;
          if (node.localName !== "Override") return;
          if ((node.getAttribute("PartName") || "") === "/xl/calcChain.xml") {
            root.removeChild(node);
          }
        });
        setEntryText(templateMap, contentTypesPart, serializeXml(contentTypesDoc));
      }
    };

    const buildActionPlanLookupFormula = (planSheetName, rowNumber) => (
      `IF($H${rowNumber}="","",IFERROR(INDEX('${String(planSheetName || "").replace(/'/g, "''")}'!$B:$B,MATCH($H${rowNumber},'${String(planSheetName || "").replace(/'/g, "''")}'!$A:$A,0)),""))`
    );

    const updateReportTableRange = (templateMap, tablePart, tableRange, lastDataRow, planSheetName) => {
      if (!tablePart || !templateMap.has(tablePart) || !tableRange) return;
      const tableDoc = parseXml(getEntryText(templateMap, tablePart), tablePart);
      const endColLetter = indexToColLetter(tableRange.end.col);
      const ref = `${indexToColLetter(tableRange.start.col)}${tableRange.start.row}:${endColLetter}${Number(lastDataRow)}`;
      tableDoc.documentElement.setAttribute("ref", ref);
      const autoFilter = getFirstChild(tableDoc.documentElement, "autoFilter");
      if (autoFilter) autoFilter.setAttribute("ref", ref);
      const tableColumns = getFirstChild(tableDoc.documentElement, "tableColumns");
      const formulaColumn = getChildElements(tableColumns, "tableColumn")[8];
      if (formulaColumn) {
        let formulaNode = getFirstChild(formulaColumn, "calculatedColumnFormula");
        if (!formulaNode) {
          formulaNode = tableDoc.createElementNS(XML_NS, "calculatedColumnFormula");
          formulaColumn.appendChild(formulaNode);
        }
        formulaNode.textContent = buildActionPlanLookupFormula(planSheetName, tableRange.start.row + 1);
      }
      setEntryText(templateMap, tablePart, serializeXml(tableDoc));
    };

    const writeActionPlanDate = (sheetDoc, row, column, value, style, date1904) => {
      const cell = setInlineStringCellValue(sheetDoc, row, column, value);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(value || "")) return;
      const time = Date.parse(value + "T00:00:00Z");
      if (!Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== value) return;
      const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
      const serial = (time - epoch) / 86400000;
      if (serial < 0) return;
      const number = sheetDoc.createElementNS(XML_NS, "v");
      number.textContent = String(!date1904 && serial <= 60 ? serial - 1 : serial);
      cell.replaceChildren(number);
      cell.setAttribute("t", "n");
      cell.setAttribute("s", style);
    };

    const populateAgreedActionPlan = (templateMap, sheetParts, planDoc, tableDoc, range, rows, labels, quarterWindow, wrappedStyle) => {
      const first = range.start.row + 1;
      const last = range.start.row + rows.length;
      rebuildReportRows(planDoc, first, range.end.row, last);
      range.end.row = last;
      const ref = `A${range.start.row}:${indexToColLetter(range.end.col)}${last}`;
      tableDoc.documentElement.setAttribute("ref", ref);
      getFirstChild(tableDoc.documentElement, "autoFilter")?.setAttribute("ref", ref);
      const columns = getChildElements(tableDoc.documentElement, "tableColumn");
      labels.headers.forEach((label, i) => {
        setInlineStringCellValue(planDoc, range.start.row, indexToColLetter(i), label);
        columns[i].setAttribute("name", label);
      });
      setInlineStringCellValue(planDoc, 2, "A", labels.summary);
      updateSheetDimension(planDoc, `A1:${indexToColLetter(range.end.col)}${getMaxSheetRowNumber(planDoc)}`);
      const styles = parseXml(getEntryText(templateMap, "xl/styles.xml"), "xl/styles.xml");
      const cellXfs = getFirstChild(styles.documentElement, "cellXfs");
      const formats = getChildElements(cellXfs, "xf");
      const base = ensureSheetCell(planDoc, first, "G").getAttribute("s") || "0";
      const dateFormat = formats[Number(base)].cloneNode(true);
      dateFormat.setAttribute("numFmtId", "14");
      dateFormat.setAttribute("applyNumberFormat", "1");
      cellXfs.appendChild(dateFormat);
      cellXfs.setAttribute("count", String(formats.length + 1));
      setEntryText(templateMap, "xl/styles.xml", serializeXml(styles));
      const wb = parseXml(getEntryText(templateMap, "xl/workbook.xml"), "xl/workbook.xml");
      const date1904 = ["1", "true"].includes(getFirstChild(wb.documentElement, "workbookPr")?.getAttribute("date1904"));
      rows.forEach((a, i) => {
        const row = first + i;
        [a.code, a.recommendation, a.verification, a.reference, a.owner].forEach((value, col) => {
          const cell = setInlineStringCellValue(planDoc, row, indexToColLetter(col), value);
          if (wrappedStyle) cell.setAttribute("s", wrappedStyle);
        });
        writeActionPlanDate(planDoc, row, "F", a.checkDate, String(formats.length), date1904);
        writeActionPlanDate(planDoc, row, "G", a.due, String(formats.length), date1904);
        setInlineStringCellValue(planDoc, row, "I", a.priority);
      });
      const guidance = ["Hinweise", "Instructions", "Istruzioni"].map((name) => sheetParts.get(name)).find(Boolean);
      if (guidance) {
        const doc = parseXml(getEntryText(templateMap, guidance), guidance);
        labels.instructions.forEach((value, i) => setInlineStringCellValue(doc, 3 + i, "A", value));
        const period = (q) => `${q.year}-Q${q.quarter}`;
        setInlineStringCellValue(doc, 7, "A", `${labels.horizon} · ${period(quarterWindow[0])} – ${period(quarterWindow.at(-1))}`);
        setEntryText(templateMap, guidance, ensureWorksheetNamespaceAliases(serializeXml(doc)));
      }
    };

    const patchActionPlanWorkbook = (templateMap, sourceRows, locale, agreedLabels) => {
      const sheetNames = resolveActionPlanSheetNames(locale);
      const sheetParts = resolveSheetParts(templateMap);
      const reportPart = sheetParts.get(sheetNames.report);
      const planPart = sheetParts.get(sheetNames.plan);
      if (!reportPart) throw new Error(`Template sheet '${sheetNames.report}' was not found.`);
      if (!planPart) throw new Error(`Template sheet '${sheetNames.plan}' was not found.`);

      const reportDoc = parseXml(getEntryText(templateMap, reportPart), reportPart);
      const planDoc = parseXml(getEntryText(templateMap, planPart), planPart);
      const planTablePart = resolveWorksheetTablePart(templateMap, planPart);
      const reportTablePart = resolveWorksheetTablePart(templateMap, reportPart);
      if (!planTablePart) throw new Error(`Template sheet '${sheetNames.plan}' is missing its table definition.`);
      if (!reportTablePart) throw new Error(`Template sheet '${sheetNames.report}' is missing its table definition.`);
      const planTableDoc = parseXml(getEntryText(templateMap, planTablePart), planTablePart);
      const planTableRange = parseRangeRef(planTableDoc.documentElement.getAttribute("ref"));
      const reportTableDoc = parseXml(getEntryText(templateMap, reportTablePart), reportTablePart);
      const reportTableRange = parseRangeRef(reportTableDoc.documentElement.getAttribute("ref"));
      if (!planTableRange) throw new Error(`Template sheet '${sheetNames.plan}' has an invalid table range.`);
      if (!reportTableRange) throw new Error(`Template sheet '${sheetNames.report}' has an invalid table range.`);
      const reportHeaderRow = Number(reportTableRange.start.row);
      const reportFirstDataRow = reportHeaderRow + 1;
      const currentLastReportRow = Number(reportTableRange.end.row);
      const reportRowCount = Math.max(sourceRows.length, 1);
      const lastReportRow = reportHeaderRow + reportRowCount;

      rebuildReportRows(reportDoc, reportFirstDataRow, currentLastReportRow, lastReportRow);
      const maxReportSheetRow = getMaxSheetRowNumber(reportDoc);
      updateSheetDimension(reportDoc, `A1:${indexToColLetter(reportTableRange.end.col)}${maxReportSheetRow}`);
      updateIgnoredErrorsRange(reportDoc, `A1:${indexToColLetter(reportTableRange.end.col)}${maxReportSheetRow}`);

      const formulaStyleId = String(ensureSheetCell(reportDoc, reportFirstDataRow, "I").getAttribute("s") || "");
      for (let rowNo = reportFirstDataRow; rowNo <= lastReportRow; rowNo += 1) {
        const index = rowNo - reportFirstDataRow;
        const source = sourceRows[index] || {
          reportRef: "",
          chapter: "",
          theme: "",
          finding: "",
          recommendation: "",
          priority: "",
        };
        setInlineStringCellValue(reportDoc, rowNo, "A", source.reportRef);
        setInlineStringCellValue(reportDoc, rowNo, "B", source.chapter);
        setInlineStringCellValue(reportDoc, rowNo, "C", source.theme);
        setInlineStringCellValue(reportDoc, rowNo, "D", source.finding);
        setInlineStringCellValue(reportDoc, rowNo, "E", source.recommendation);
        setInlineStringCellValue(reportDoc, rowNo, "F", source.priority);
        setInlineStringCellValue(reportDoc, rowNo, "G", agreedLabels?.decision || "");
        setInlineStringCellValue(reportDoc, rowNo, "H", source.code || "");
        setFormulaCellValue(
          reportDoc,
          rowNo,
          "I",
          buildActionPlanLookupFormula(sheetNames.plan, rowNo),
          formulaStyleId,
        );
        setInlineStringCellValue(reportDoc, rowNo, "J", "");
      }
      updateReportTableRange(templateMap, reportTablePart, reportTableRange, lastReportRow, sheetNames.plan);

      const quarterWindow = quarterWindowFromDate(new Date(), agreedLabels ? ACTION_PLAN_TEMPLATE_MAX_QUARTERS : undefined);
      if (agreedLabels) {
        const wrapStyle = ensureSheetCell(reportDoc, reportFirstDataRow, "D").getAttribute("s");
        populateAgreedActionPlan(templateMap, sheetParts, planDoc, planTableDoc, planTableRange, sourceRows, agreedLabels, quarterWindow, wrapStyle);
        setEntryText(templateMap, planTablePart, serializeXml(planTableDoc));
      }
      for (let i = 0; i < ACTION_PLAN_TEMPLATE_MAX_QUARTERS; i += 1) {
        const item = quarterWindow[i];
        const colLetter = indexToColLetter(ACTION_PLAN_PLAN_QUARTER_START_COL + i);
        setInlineStringCellValue(planDoc, ACTION_PLAN_PLAN_YEAR_ROW, colLetter, item ? String(item.year) : "");
        setInlineStringCellValue(planDoc, ACTION_PLAN_PLAN_QUARTER_ROW, colLetter, item ? `${item.year}-Q${item.quarter}` : "");
      }
      updateQuarterHeaderMerges(planDoc, quarterWindow);
      updateActionPlanTableHeaders(templateMap, planTablePart, quarterWindow);
      updateWorkbookFilterRanges(templateMap, {
        [sheetNames.plan]: planTableRange,
        [sheetNames.report]: {
          start: reportTableRange.start,
          end: { col: reportTableRange.end.col, row: lastReportRow },
        },
      });
      removeCalcChain(templateMap);

      setEntryText(templateMap, reportPart, ensureWorksheetNamespaceAliases(serializeXml(reportDoc)));
      setEntryText(templateMap, planPart, ensureWorksheetNamespaceAliases(serializeXml(planDoc)));
    };

    const exportLibraryExcel = async () => {
      if (!runtime.dirHandle) {
        setStatus(t("project_open_folder_first"));
        return;
      }
      if (!window.XLSX?.utils?.book_new) {
        throw new Error("XLSX export library is not available.");
      }
      let library = await loadLibraryFile();
      if (!library) {
        library = await loadLibraryFromProject();
      }
      if (!library) {
        throw new Error("Library file not found. Generate or update the library first.");
      }
      seeds.validateKnowledgeBase(library);
      const locale = state.project?.meta?.locale || "de-CH";
      const localeBase = String(locale).toLowerCase().split("-")[0] || "de";
      const workbook = window.XLSX.utils.book_new();
      const appendSheet = (name, rows) => {
        const safeName = String(name || "Sheet").slice(0, 31);
        const data = Array.isArray(rows) && rows.length ? rows : [{}];
        const sheet = window.XLSX.utils.json_to_sheet(data);
        window.XLSX.utils.book_append_sheet(workbook, sheet, safeName);
      };

      const structureRows = (library.structure?.items || []).map((item, index) => {
        const itemId = String(item?.id || "");
        const entryId = String(item?.collapsedId || item?.groupId || itemId);
        return {
          row: index + 1,
          id: itemId,
          entryId,
          collapsedId: item?.collapsedId || "",
          groupId: item?.groupId || "",
          originalId: item?.originalId || "",
          chapter: item?.chapter || "",
          chapterLabel: item?.chapterLabel || "",
          sectionLabel: item?.sectionLabel || "",
          question: toFlatText(item?.question || ""),
        };
      });

      const compareIds = typeof stateHelpers.compareIdSegments === "function"
        ? stateHelpers.compareIdSegments
        : ((a, b) => String(a || "").localeCompare(String(b || ""), "de", { numeric: true }));
      const libraryRows = (library.library?.entries || [])
        .map((entry) => ({
          entryId: entry?.id || "",
          finding: toFlatText(entry?.finding || ""),
          recommendation: toFlatText(entry?.recommendation || ""),
        }))
        .sort((a, b) => compareIds(a.entryId, b.entryId));

      const chapterPositiveRows = Object.entries(library.library?.chapterPositives || {})
        .map(([chapterId, value]) => {
          if (typeof value === "string") {
            return {
              chapterId,
              text: toFlatText(value),
            };
          }
          return {
            chapterId,
            text: toFlatText(value?.text || ""),
          };
        })
        .sort((a, b) => compareIds(a.chapterId, b.chapterId));
      const chapterFrontMatterRows = Object.entries(library.library?.chapterFrontMatter || {})
        .map(([chapterId, value]) => ({
          chapterId,
          text: toFlatText(typeof value === "string" ? value : value?.text || ""),
        }))
        .sort((a, b) => compareIds(a.chapterId, b.chapterId));

      const toTagRows = (tags, group) => {
        const sorted = group === "observations"
          ? sortTagOptionsAlpha(tags, localeBase)
          : (tags || []).map(normalizeTagOption).filter(Boolean);
        if (group === "report") {
          sorted.sort((a, b) => compareIds(a.value, b.value));
        }
        return sorted.map((tag) => ({ value: tag.value, label: tag.label }));
      };

      const reportTagRows = toTagRows(library.tags?.report || [], "report")
        .filter((tag) => !isObservationReportTag(tag.value));
      const observationTagRows = toTagRows(library.tags?.observations || [], "observations");
      const observationLibraryRows = (library.library?.observations || [])
        .map(normalizeObservationLibraryEntry)
        .filter(Boolean)
        .sort((a, b) => String(a.label || a.value || "")
          .localeCompare(String(b.label || b.value || ""), localeBase, { numeric: true }));
      const trainingTagRows = toTagRows(library.tags?.training || [], "training")
        .sort((a, b) => a.label.localeCompare(b.label, localeBase, { numeric: true }));

      const nowIso = new Date().toISOString();
      appendSheet("Meta", [{
        schemaVersion: library.schemaVersion || "",
        locale: library.meta?.locale || "",
        sourceLibrary: stateHelpers.getLibraryFileName(state.project.meta || {}),
        exportedAt: nowIso,
      }]);
      appendSheet("Structure", structureRows);
      appendSheet("LibraryEntries", libraryRows);
      appendSheet("Observations", observationLibraryRows);
      appendSheet("ChapterPositives", chapterPositiveRows);
      appendSheet("ChapterFrontMatter", chapterFrontMatterRows);
      appendSheet("TagsReport", reportTagRows);
      appendSheet("TagsObservations", observationTagRows);
      appendSheet("TagsTraining", trainingTagRows);

      const stamp = nowIso.slice(0, 10);
      const jsonName = stateHelpers.getLibraryFileName(state.project.meta || {});
      const baseName = jsonName.replace(/\.json$/i, "");
      const xlsxName = `${baseName}_${stamp}.xlsx`;
      const arrayBuffer = window.XLSX.write(workbook, { type: "array", bookType: "xlsx" });
      await writeBinaryFile(runtime.dirHandle, xlsxName, arrayBuffer, xlsxName);
      setStatus(tf("status_library_excel_exported", "Library Excel exported: {filename}", { filename: xlsxName }));
      debug.logLine("info", `Library Excel exported: ${xlsxName}`);
    };

    const exportActionPlanExcel = async () => {
      if (!runtime.dirHandle) {
        setStatus(t("project_open_folder_first"));
        return null;
      }
      if (typeof unzipAllEntries !== "function" || typeof buildZipStore !== "function") {
        throw new Error("ZIP workbook helpers are unavailable.");
      }

      const assessment = state.project?.asaV2;
      const locale = String(assessment?.language || state.project?.meta?.locale || "de-CH");
      const agreedLabels = assessment?.version === 2 ? actionPlanV2Labels[getLocaleBase(locale)] : null;
      const sourceRows = agreedLabels ? buildAgreedActionRows(state.project) : buildActionPlanReportRows();
      if (!sourceRows.length) {
        throw new Error(agreedLabels?.empty || "No included report items available for action plan export.");
      }
      const templatePath = resolveActionPlanTemplatePath(locale);
      const templateFile = await resolveProjectOrBundledTemplateFile(
        runtime.dirHandle,
        templatePath,
        "Action plan",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );

      const entries = await unzipAllEntries(await templateFile.arrayBuffer());
      const templateMap = new Map(entries.map((entry) => [normalizeZipPartName(entry.name), entry]));
      patchActionPlanWorkbook(templateMap, sourceRows, locale, agreedLabels);

      const outputBytes = buildZipStore(Array.from(templateMap.values()));
      const outputsDir = await getOutputsDirectory(runtime.dirHandle);
      const stamp = new Date().toISOString().slice(0, 10);
      const companySlug = toFileSafeSlug(
        state.project?.meta?.company || state.project?.meta?.projectName || "",
        "Company",
      );
      const outName = `${stamp}-${companySlug}-${actionPlanOutputStem(locale)}.xlsx`;
      await writeBinaryFile(outputsDir, outName, outputBytes, `outputs/${outName}`);
      debug.logLine("info", `Action plan exported: outputs/${outName}`);
      return { savedAs: `outputs/${outName}` };
    };

    const generateLibrary = async () => {
      if (!runtime.dirHandle) return;
      normalizeHelpers.ensureProjectMeta(state.project, ctx.i18n.setLocale);
      const locale = state.project.meta?.locale || "de-CH";
      const seedFilename = seeds.getKnowledgeBaseFilename(locale);
      let knowledgeBase = await loadLibraryFile();
      if (!knowledgeBase) {
        knowledgeBase = await seeds.readSeedFromProject(runtime.dirHandle, seedFilename);
      }
      if (!knowledgeBase) {
        knowledgeBase = await seeds.readSeedFromHttp(seedFilename);
      }
      if (!knowledgeBase) {
        setStatus(t("status_knowledge_base_not_found"));
        debug.logLine("error", "Knowledge base seed not found.");
        return;
      }
      try {
        seeds.validateKnowledgeBase(knowledgeBase);
      } catch (err) {
        setStatus(tf("status_invalid_knowledge_base", "Invalid knowledge base: {error}", { error: err.message || err }));
        debug.logLine("error", `Invalid knowledge base: ${err.message || err}`);
        return;
      }

      const latestSidecar = await sidecarStorage.readSidecar(runtime.dirHandle, { allowMissing: true });

      const photoTags = latestSidecar?.photos?.photoTagOptions || runtime.sidecarDoc?.photos?.photoTagOptions;
      const normalizedPhotoTags = photoTags ? seeds.normalizeTagGroups(photoTags) : null;
      const localeBase = String(locale).toLowerCase().split("-")[0] || "de";
      const observationTagOptions = sortTagOptionsAlpha(
        normalizedPhotoTags?.observations || knowledgeBase.tags?.observations || [],
        localeBase,
      );

      const existingEntries = (knowledgeBase.library?.entries || [])
        .filter((entry) => !String(entry?.id || "").startsWith("4.8."));
      const entriesMap = new Map(existingEntries.map((entry) => [entry.id, entry]));
      const observationEntriesMap = buildObservationLibraryMap(knowledgeBase.library?.observations || []);
      const existingChapterPositives = (
        knowledgeBase.library
        && typeof knowledgeBase.library.chapterPositives === "object"
        && !Array.isArray(knowledgeBase.library.chapterPositives)
      ) ? structuredClone(knowledgeBase.library.chapterPositives) : {};
      const existingChapterFrontMatter = (
        knowledgeBase.library
        && typeof knowledgeBase.library.chapterFrontMatter === "object"
        && !Array.isArray(knowledgeBase.library.chapterFrontMatter)
      ) ? structuredClone(knowledgeBase.library.chapterFrontMatter) : {};
      const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
      let applied = 0;

      state.project.chapters.forEach((chapter) => {
        chapter.rows.forEach((row) => {
          if (row.kind === "section") return;
          if (String(chapter?.id || "") === "4.8") return;
          normalizeHelpers.ensureWorkstateDefaults(row);
          const ws = row.workstate;
          const entry = entriesMap.get(row.id) || { id: row.id };
          let rowApplied = false;

          const findingAction = ws.findingLibraryAction || "off";
          if (findingAction !== "off") {
            const findingText = stateHelpers.getFindingText(row).trim();
            if (findingText) {
              const findingHash = stateHelpers.hashText(findingText);
              if (ws.findingLibraryHash !== findingHash) {
                if (findingAction === "replace") {
                  entry.finding = findingText;
                } else if (findingAction === "append") {
                  const existing = stateHelpers.toText(entry.finding).trim();
                  entry.finding = existing ? `${existing}\n\n${findingText}` : findingText;
                }
                ws.findingLibraryHash = findingHash;
                rowApplied = true;
              }
            }
          }

          const action = ws.libraryAction || "off";
          if (action !== "off") {
            const text = stateHelpers.getRecommendationText(row).trim();
            if (text) {
              const currentHash = stateHelpers.hashText(text);
              if (ws.libraryHash !== currentHash) {
                if (action === "replace") {
                  entry.recommendation = text;
                } else if (action === "append") {
                  const existing = stateHelpers.toText(entry.recommendation).trim();
                  entry.recommendation = existing ? `${existing}\n\n${text}` : text;
                }
                ws.libraryHash = currentHash;
                rowApplied = true;
              }
            }
          }

          if (entry.finding == null && row.master?.finding) {
            entry.finding = row.master.finding;
          }
          if (rowApplied) {
            entriesMap.set(row.id, entry);
            applied += 1;
          } else if (!entriesMap.has(row.id) && (entry.finding != null || entry.recommendation != null)) {
            entriesMap.set(row.id, entry);
          }
        });

        if (typeof normalizeHelpers.ensureChapterMetaDefaults === "function") {
          normalizeHelpers.ensureChapterMetaDefaults(chapter);
        }
        const chapterMeta = chapter?.meta || {};
        const frontMatterAction = String(chapterMeta.frontMatterLibraryAction || "off").toLowerCase();
        const chapterId = String(chapter?.id || "").trim();
        if (chapterId === "0" && ["append", "replace"].includes(frontMatterAction)) {
          const frontMatterText = stateHelpers.toText(chapterMeta.frontMatterText).trim();
          const frontMatterHash = stateHelpers.hashText(frontMatterText);
          if (frontMatterText && chapterMeta.frontMatterLibraryHash !== frontMatterHash) {
            const currentEntry = existingChapterFrontMatter[chapterId];
            const previousText = typeof currentEntry === "string"
              ? currentEntry
              : stateHelpers.toText(currentEntry?.text);
            const normalizedPrevious = previousText.trim();
            const alreadyAppended = normalizedPrevious === frontMatterText
              || normalizedPrevious.endsWith(`\n\n${frontMatterText}`);
            const nextText = frontMatterAction === "append" && normalizedPrevious && !alreadyAppended
              ? `${normalizedPrevious}\n\n${frontMatterText}`
              : (frontMatterAction === "append" && alreadyAppended ? normalizedPrevious : frontMatterText);
            existingChapterFrontMatter[chapterId] = nextText;
            chapterMeta.frontMatterLibraryHash = frontMatterHash;
            if (nextText !== normalizedPrevious) applied += 1;
          }
        }
        const chapterAction = String(chapterMeta.positivesLibraryAction || "off").toLowerCase();
        if (!["append", "replace"].includes(chapterAction)) return;
        if (!chapterId) return;
        const text = stateHelpers.toText(chapterMeta.positivesText).trim();
        if (!text) return;
        const currentHash = stateHelpers.hashText(text);
        if (chapterMeta.positivesLibraryHash === currentHash) return;
        const currentEntry = existingChapterPositives[chapterId];
        const previousText = typeof currentEntry === "string"
          ? currentEntry
          : stateHelpers.toText(currentEntry?.text);
        let nextText = text;
        if (chapterAction === "append") {
          const existing = previousText.trim();
          nextText = existing ? `${existing}\n\n${text}` : text;
        }
        existingChapterPositives[chapterId] = nextText;
        chapterMeta.positivesLibraryHash = currentHash;
        applied += 1;
      });

      const output = structuredClone(knowledgeBase);
      output.schemaVersion = "1.1";
      output.meta = {
        ...(output.meta || {}),
        author: state.project.meta.moderator || state.project.meta.author || "",
        initials: state.project.meta.moderatorInitials || state.project.meta.initials || "",
        moderator: state.project.meta.moderator || "",
        moderatorInitials: state.project.meta.moderatorInitials || "",
        coModerator: state.project.meta.coModerator || "",
        coModeratorInitials: state.project.meta.coModeratorInitials || "",
        locale: state.project.meta.locale || "",
        updatedAt: new Date().toISOString(),
      };
      output.library = output.library || { entries: [] };
      output.library.entries = Array.from(entriesMap.values()).map((entry) => {
        const cleanEntry = structuredClone(entry);
        delete cleanEntry.lastUsed;
        return cleanEntry;
      });
      const observationChapter = state.project.chapters.find((chapter) => String(chapter?.id || "") === "4.8");
      const observationRows = (observationChapter?.rows || []).filter((row) => row?.kind !== "section");
      const observationRowByKey = new Map();
      observationRows.forEach((row) => {
        const keys = [row?.tag, row?.titleOverride];
        keys.forEach((key) => {
          const normalized = String(key || "").trim();
          if (!normalized || observationRowByKey.has(normalized)) return;
          observationRowByKey.set(normalized, row);
        });
      });
      output.library.observations = observationTagOptions.map((option) => {
        const existing = observationEntriesMap.get(option.value) || observationEntriesMap.get(option.label) || {
          value: option.value,
          label: option.label,
          finding: "",
          recommendation: "",
        };
        const next = {
          value: option.value,
          label: option.label,
          finding: existing.finding || "",
          recommendation: existing.recommendation || "",
        };
        const row = observationRowByKey.get(option.value) || observationRowByKey.get(option.label);
        if (!row) return next;
        normalizeHelpers.ensureWorkstateDefaults(row);
        const ws = row.workstate || {};
        const findingAction = String(ws.findingLibraryAction || "off").toLowerCase();
        if (findingAction !== "off") {
          const findingText = stateHelpers.getFindingText(row).trim();
          if (findingText) {
            if (findingAction === "replace") {
              next.finding = findingText;
            } else if (findingAction === "append") {
              const existingFinding = String(next.finding || "").trim();
              next.finding = existingFinding ? `${existingFinding}\n\n${findingText}` : findingText;
            }
            ws.findingLibraryHash = stateHelpers.hashText(findingText);
            applied += 1;
          }
        }
        const recommendationAction = String(ws.libraryAction || "off").toLowerCase();
        if (recommendationAction !== "off") {
          const recommendationText = stateHelpers.getRecommendationText(row).trim();
          if (recommendationText) {
            if (recommendationAction === "replace") {
              next.recommendation = recommendationText;
            } else if (recommendationAction === "append") {
              const existingRecommendation = String(next.recommendation || "").trim();
              next.recommendation = existingRecommendation ? `${existingRecommendation}\n\n${recommendationText}` : recommendationText;
            }
            ws.libraryHash = stateHelpers.hashText(recommendationText);
            applied += 1;
          }
        }
        return next;
      });
      output.library.chapterPositives = Object.fromEntries(
        Object.entries(existingChapterPositives).map(([chapterId, value]) => [
          chapterId,
          typeof value === "string" ? value : stateHelpers.toText(value?.text),
        ]),
      );
      output.library.chapterFrontMatter = Object.fromEntries(
        Object.entries(existingChapterFrontMatter).map(([chapterId, value]) => [
          chapterId,
          typeof value === "string" ? value : stateHelpers.toText(value?.text),
        ]),
      );
      output.tags = output.tags || { report: [], observations: [], training: [] };

      const applySummaryOrder = () => {
        const chapter = state.project.chapters.find((item) => item.id === "0");
        if (!chapter || !Array.isArray(output.structure?.items)) return;
        const order = chapter.meta?.order;
        if (!Array.isArray(order) || !order.length) return;
        const items = output.structure.items;
        const summaryItems = items.filter((item) => {
          const id = String(item?.id || "");
          const chapterId = String(item?.chapter || "");
          return id.startsWith("0.") || chapterId === "0";
        });
        const otherItems = items.filter((item) => !summaryItems.includes(item));
        const byId = new Map(summaryItems.map((item) => [String(item.id || ""), item]));
        const ordered = [];
        order.forEach((id) => {
          const item = byId.get(String(id));
          if (item && !ordered.includes(item)) ordered.push(item);
        });
        summaryItems.forEach((item) => {
          if (!ordered.includes(item)) ordered.push(item);
        });
        output.structure.items = [...ordered, ...otherItems];
      };

      const applyObservationTagOrder = () => {
        if (!Array.isArray(output.tags?.observations)) return;
        output.tags.observations = sortTagOptionsAlpha(output.tags.observations, localeBase);
      };
      if (photoTags) {
        output.tags.report = (normalizedPhotoTags.report || output.tags.report || [])
          .map(normalizeTagOption)
          .filter(Boolean)
          .filter((tag) => !isObservationReportTag(tag.value));
        output.tags.observations = normalizedPhotoTags.observations || output.tags.observations || [];
        output.tags.training = normalizedPhotoTags.training || output.tags.training || [];
      }

      applySummaryOrder();
      applyObservationTagOrder();

      await saveLibraryFile(output, timestamp);
      await saveSidecar();
      if (applied === 0) {
        setStatus(t("status_library_zero_changes"));
      } else {
        setStatus(tf("status_library_updated", "Library updated ({count} changes).", { count: applied }));
      }
      debug.logLine("info", `Library updated (${applied} changes).`);
    };

    const bootstrapProjectFromSeed = async (locale, options = {}) => {
      if (!runtime.dirHandle) {
        throw new Error("Open project folder first.");
      }
      const requestedLocale = String(locale || "").trim();
      if (!requestedLocale) {
        throw new Error("Select a report language before loading seed content.");
      }
      const isNewAssessment = runtime.awaitingLocaleBootstrap && deps.asaV2 && /^(de|fr)(?:-|$)/i.test(requestedLocale);
      const assessment = isNewAssessment ? (options.assessment || await deps.asaV2.loadSeed(requestedLocale)) : null;
      if (isNewAssessment && assessment?.version !== 2) {
        throw new Error(/^fr/i.test(requestedLocale)
          ? "Le questionnaire MSST ne s’est pas chargé. Sélectionnez de nouveau la langue."
          : "Der ASA-Fragebogen konnte nicht geladen werden. Bitte die Sprache erneut auswählen.");
      }
      const seedBase = await loadSeedKnowledgeBase(requestedLocale);
      if (!seedBase) {
        throw new Error(`Knowledge base seed not found for locale ${requestedLocale}.`);
      }
      const existingMeta = isPlainObject(state.project?.meta) ? structuredClone(state.project.meta) : {};
      let project = seeds.buildProjectFromKnowledgeBase(seedBase);
      project.meta = {
        ...(isPlainObject(project?.meta) ? project.meta : {}),
        ...existingMeta,
        locale: requestedLocale,
        createdAt: existingMeta.createdAt || project?.meta?.createdAt || new Date().toISOString(),
      };
      if (assessment) project.asaV2 = assessment;
      project = normalizeHelpers.normalizeProject(project, ctx.i18n.setLocale,
        assessment ? seeds.buildLibraryMap?.(seedBase) : undefined);
      state.project = project;
      normalizeHelpers.syncObservationChapterRows(state.project, runtime.sidecarDoc);
      state.spiderOverrides = runtime.sidecarDoc?.spider?.overrides || {};
      state.selectedChapterId = assessment ? window.AutoBerichtAssessmentEditor.VIEW_ID : "__project__";
      runtime.awaitingLocaleBootstrap = false;
      runtime.pendingBootstrapWrite = options.deferSave === true;
      renderApi.buildPhotoIndex();
      renderApi.render();
      if (options.deferSave !== true) {
        await saveSidecar();
      }
      const deferredMsg = options.deferSave === true
        ? t("status_seed_loaded_deferred")
        : t("status_seed_loaded_saved");
      setStatus(deferredMsg);
      debug.logLine("info", deferredMsg);
      return { ok: true, deferred: options.deferSave === true };
    };

    return {
      extractReportProject,
      mergeSidecar,
      loadProjectFromFolder,
      saveSidecar,
      backupSidecar,
      loadLibraryFile,
      saveLibraryFile,
      generateLibrary,
      exportLibraryExcel,
      exportActionPlanExcel,
      bootstrapProjectFromSeed,
    };
  };

  window.AutoBerichtSidecar = { init };
})();
