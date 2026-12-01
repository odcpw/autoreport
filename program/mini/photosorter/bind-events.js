(() => {
  const bind = (ctx, deps) => {
    const { state, runtime, setStatus, debug } = ctx;
    const { t, tf } = ctx.i18n;
    const { elements, tagsApi, photosApi, ioApi, renderApi, actions } = deps;

    const ensureFsAccess = () => {
      if (!window.showDirectoryPicker) {
        setStatus(t("status_fs_api_unavailable"));
        if (elements.pickProjectBtn) {
          elements.pickProjectBtn.disabled = true;
        }
        if (elements.firstRunPickBtn) {
          elements.firstRunPickBtn.disabled = true;
        }
        return false;
      }
      return true;
    };

    const enableActions = () => {
      const hasProject = !!state.projectHandle;
      const hasVisiblePhotos = photosApi.getFilteredPhotos().length > 0;
      const hasFilters =
        state.filterMode !== "all"
        || !!photosApi.hasActiveTagFilters?.();
      if (elements.loadSidecarBtn) elements.loadSidecarBtn.disabled = !hasProject;
      if (elements.pickPhotosBtn) elements.pickPhotosBtn.disabled = !hasProject;
      if (elements.saveSidecarBtn) elements.saveSidecarBtn.disabled = !hasProject;
      if (elements.filterToggleBtn) elements.filterToggleBtn.disabled = state.photos.length === 0;
      if (elements.countToggleBtn) elements.countToggleBtn.disabled = !hasProject;
      if (elements.prevBtn) elements.prevBtn.disabled = !hasVisiblePhotos;
      if (elements.nextBtn) elements.nextBtn.disabled = !hasVisiblePhotos;
      if (elements.importActionBtn) elements.importActionBtn.disabled = !hasProject;
      if (elements.rescanPhotosBtn) elements.rescanPhotosBtn.disabled = !hasProject;
      if (elements.exportActionBtn) elements.exportActionBtn.disabled = !hasProject;
      if (elements.photoClearFiltersBtn) elements.photoClearFiltersBtn.disabled = !hasFilters;
    };

    const openSettings = () => {
      if (!elements.settingsModal) return;
      elements.settingsModal.classList.add("is-open");
      elements.settingsModal.setAttribute("aria-hidden", "false");
      renderApi.renderObservationTagList({ reset: true });
    };

    const setFirstRunVisible = (visible) => {
      if (!elements.firstRunModal) return;
      if (visible) {
        elements.firstRunModal.classList.add("is-open");
        elements.firstRunModal.setAttribute("aria-hidden", "false");
      } else {
        elements.firstRunModal.classList.remove("is-open");
        elements.firstRunModal.setAttribute("aria-hidden", "true");
      }
    };

    const closeSettings = () => {
      if (!elements.settingsModal) return;
      elements.settingsModal.classList.remove("is-open");
      elements.settingsModal.setAttribute("aria-hidden", "true");
    };

    const openImportModal = () => {
      if (!elements.importModal) return;
      elements.importModal.classList.add("is-open");
      elements.importModal.setAttribute("aria-hidden", "false");
    };

    const closeImportModal = () => {
      if (!elements.importModal) return;
      elements.importModal.classList.remove("is-open");
      elements.importModal.setAttribute("aria-hidden", "true");
    };

    const addObservationTag = () => {
      if (!elements.obsTagInput) return;
      const value = elements.obsTagInput.value.trim();
      if (!value) return;
      const existing = state.tagOptions.observations || [];
      if (!existing.some((option) => option.value === value)) {
        state.tagOptions.observations = tagsApi.sortOptionsForGroup("observations", [
          ...existing,
          { value, label: value },
        ]);
        ioApi.scheduleAutosave();
        renderApi.renderAll();
        renderApi.renderObservationTagList();
      }
      elements.obsTagInput.value = "";
    };

    if (elements.statusCloseBtn) {
      elements.statusCloseBtn.addEventListener("click", () => {
        renderApi.setStatusHidden(true);
      });
    }

    const pickProjectFolder = async () => {
      if (!ensureFsAccess()) return;
      try {
        let nextHandle;
        try {
          nextHandle = await window.showDirectoryPicker({ mode: "readwrite", id: "autobericht-project" });
        } catch (err) {
          if (!(err instanceof TypeError)) throw err;
          nextHandle = await window.showDirectoryPicker({ mode: "readwrite" });
        }
        await ioApi.flushAutosave();
        await runtime.saveQueue;
        state.projectHandle = nextHandle;
        if (ctx.fs?.saveHandle) {
          try {
            await ctx.fs.saveHandle(state.projectHandle);
          } catch (err) {
            debug.logLine("warn", `Project folder opened, but its handle could not be remembered: ${err.message || err}`);
          }
        }
        setStatus(tf("status_project_folder", "Project folder: {name}", { name: state.projectHandle.name }));
        setFirstRunVisible(false);
        await ioApi.loadProjectSidecar();
      } catch (err) {
        const canceled = err?.name === "AbortError";
        setStatus(canceled
          ? t("status_project_pick_canceled")
          : tf("status_project_load_failed", "Project load failed: {error}", { error: err.message || err }));
        debug.logLine(canceled ? "info" : "error", `Project picker/load: ${err.message || err}`);
      }
      enableActions();
    };

    if (elements.pickProjectBtn) {
      elements.pickProjectBtn.addEventListener("click", pickProjectFolder);
    }
    if (elements.firstRunPickBtn) {
      elements.firstRunPickBtn.addEventListener("click", pickProjectFolder);
    }

    if (elements.loadSidecarBtn) {
      elements.loadSidecarBtn.addEventListener("click", async () => {
        try {
          await ioApi.loadProjectSidecar();
        } catch (err) {
          setStatus(tf("status_project_load_failed", "Project load failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Project load failed: ${err.message || err}`);
        }
      });
    }

    if (elements.pickPhotosBtn) {
      elements.pickPhotosBtn.addEventListener("click", () => {
        openImportModal();
      });
    }

    if (elements.importActionBtn) {
      elements.importActionBtn.addEventListener("click", async () => {
        try {
          if (!state.projectHandle) {
            setStatus(t("project_open_folder_first"));
            return;
          }
          if (!ctx.photoImport?.importRawPhotos) {
            setStatus(t("status_photo_import_module_missing"));
            return;
          }
          const result = await ctx.photoImport.importRawPhotos({
            projectHandle: state.projectHandle,
            getNestedDirectory: ioApi.getNestedDirectory,
            isImageFile: photosApi.isImageFile,
            setStatus,
            resizeMax: ctx.constants.RESIZE_MAX,
            resizeQuality: ctx.constants.RESIZE_QUALITY,
            translate: tf,
          });
          if (!result?.resizedHandle) return;
          state.photoRootName = result.photoRootName || "";
          state.photoHandle = state.photoRootName && typeof ioApi.getDirectoryFromPath === "function"
            ? await ioApi.getDirectoryFromPath(state.projectHandle, state.photoRootName)
            : result.resizedHandle;
          if (state.projectDoc) {
            state.projectDoc.photoRoot = state.photoRootName;
          }
          await ioApi.saveProjectSidecar();
          await photosApi.scanPhotos();
          const imported = Number(result.importedCount) || 0;
          const skipped = Number(result.skippedCount) || 0;
          const movedVideos = Number(result.movedVideoCount) || 0;
          const parts = [];
          parts.push(tf("status_imported_photos", "Imported {count} photos", { count: imported }));
          if (skipped > 0) parts.push(tf("status_skipped_photos", "skipped {count} already present", { count: skipped }));
          if (movedVideos > 0) parts.push(tf("status_moved_videos", "moved {count} videos to photos/videos", { count: movedVideos }));
          const fileDates = Number(result.fileDateCount) || 0;
          if (fileDates > 0) parts.push(tf("status_photo_file_dates", "{count} with file date (capture time unavailable)", { count: fileDates }));
          setStatus(`${parts.join(", ")}.`);
        } catch (err) {
          setStatus(tf("status_import_failed", "Import failed: {error}", { error: err.message || err }));
        }
      });
    }

    if (elements.exportActionBtn) {
      elements.exportActionBtn.addEventListener("click", async () => {
        try {
          if (!state.projectHandle) {
            setStatus(t("project_open_folder_first"));
            return;
          }
          if (!ctx.photoImport?.exportTaggedPhotos) {
            setStatus(t("status_photo_export_module_missing"));
            return;
          }
          if (!state.photoHandle) {
            await ioApi.setDefaultPhotoHandle();
          }
          if (!state.photoHandle) {
            setStatus(t("status_photo_folder_missing_scan"));
            return;
          }
          if (!state.photos.length) {
            await photosApi.scanPhotos();
          }
          const result = await ctx.photoImport.exportTaggedPhotos({
            projectHandle: state.projectHandle,
            getNestedDirectory: ioApi.getNestedDirectory,
            setStatus,
            photos: state.photos,
            tagOptions: state.tagOptions,
            locale: state.sidecarDoc?.report?.project?.asaV2?.language || state.sidecarDoc?.report?.project?.meta?.locale || document.documentElement?.getAttribute("lang") || "de-CH",
            translate: tf,
          });
          if (result?.count !== undefined) {
            const copyCount = result.copyCount;
            const label = copyCount && copyCount !== result.count
              ? tf("status_photo_copy_count", "{copies} copies ({photos} photos)", { copies: copyCount, photos: result.count })
              : tf("status_photo_count", "{count} photos", { count: result.count });
            setStatus(tf("status_exported_photos", "Exported {label} to {folder}", { label, folder: result.exportRootName }));
          }
        } catch (err) {
          setStatus(tf("status_export_failed", "Export failed: {error}", { error: err.message || err }));
        }
      });
    }

    if (elements.rescanPhotosBtn) {
      elements.rescanPhotosBtn.addEventListener("click", async () => {
        if (!state.projectHandle) {
          setStatus(t("project_open_folder_first"));
          return;
        }
        if (!state.photoHandle) {
          await ioApi.setDefaultPhotoHandle();
        }
        if (!state.photoHandle) {
          setStatus(t("status_photo_folder_missing_import"));
          return;
        }
        await photosApi.scanPhotos();
      });
    }

    if (elements.saveSidecarBtn) {
      elements.saveSidecarBtn.addEventListener("click", async () => {
        try {
          await ioApi.saveProjectSidecar();
        } catch (err) {
          setStatus(tf("status_save_failed", "Save failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Save failed: ${err.message || err}`);
        }
      });
    }

    if (elements.openSettingsBtn) {
      elements.openSettingsBtn.addEventListener("click", openSettings);
    }
    if (elements.settingsCloseBtn) {
      elements.settingsCloseBtn.addEventListener("click", closeSettings);
    }
    if (elements.settingsBackdrop) {
      elements.settingsBackdrop.addEventListener("click", closeSettings);
    }
    if (elements.importCloseBtn) {
      elements.importCloseBtn.addEventListener("click", closeImportModal);
    }
    if (elements.importBackdrop) {
      elements.importBackdrop.addEventListener("click", closeImportModal);
    }
    if (elements.obsTagAddBtn) {
      elements.obsTagAddBtn.addEventListener("click", addObservationTag);
    }
    if (elements.obsTagInput) {
      elements.obsTagInput.addEventListener("keydown", (event) => {
        if (event.key !== "Enter") return;
        event.preventDefault();
        addObservationTag();
      });
    }

    if (elements.photoUnsortedBtn) {
      elements.photoUnsortedBtn.addEventListener("click", () => {
        actions.setPhotoUnsorted();
      });
    }

    if (elements.photoClearFiltersBtn) {
      elements.photoClearFiltersBtn.addEventListener("click", () => {
        actions.clearTagFilters();
      });
    }

    if (elements.filterToggleBtn) {
      elements.filterToggleBtn.addEventListener("click", () => {
        state.filterMode = state.filterMode === "all" ? "unsorted" : "all";
        state.keepPath = "";
        elements.filterToggleBtn.textContent = state.filterMode === "all"
          ? t("status_show_unsorted")
          : t("status_show_all");
        state.currentIndex = 0;
        renderApi.renderAll();
      });
    }

    if (elements.countToggleBtn) {
      elements.countToggleBtn.addEventListener("click", () => {
        state.showTagCounts = !state.showTagCounts;
        try {
          window.localStorage?.setItem("photosorterShowCounts", state.showTagCounts ? "1" : "0");
        } catch (err) {
          debug.logLine("warn", `Could not remember photo count preference: ${err.message || err}`);
        }
        renderApi.renderPanels();
        renderApi.renderAll();
      });
    }

    if (elements.layoutEl && elements.layoutSplitterEl) {
      let dragStartX = 0;
      let dragStartWidth = 0;
      const minWidth = 320;
      const maxRatio = 0.75;

      const onMove = (event) => {
        const rect = elements.layoutEl.getBoundingClientRect();
        const delta = event.clientX - dragStartX;
        const maxWidth = rect.width * maxRatio;
        const next = Math.min(Math.max(dragStartWidth + delta, minWidth), maxWidth);
        elements.layoutEl.style.setProperty("--viewer-width", `${next}px`);
      };

      const stopDrag = () => {
        document.removeEventListener("pointermove", onMove);
        document.removeEventListener("pointerup", stopDrag);
        document.body.style.userSelect = "";
      };

      elements.layoutSplitterEl.addEventListener("pointerdown", (event) => {
        event.preventDefault();
        const viewerRect = elements.layoutEl.querySelector(".viewer")?.getBoundingClientRect();
        dragStartWidth = viewerRect?.width || elements.layoutEl.clientWidth * 0.6;
        dragStartX = event.clientX;
        document.body.style.userSelect = "none";
        document.addEventListener("pointermove", onMove);
        document.addEventListener("pointerup", stopDrag);
      });
    }

    const stepPhoto = (delta) => {
      const currentPath = photosApi.getCurrentPhoto()?.path || "";
      state.keepPath = "";
      const filtered = photosApi.getFilteredPhotos();
      if (!filtered.length) {
        state.currentIndex = 0;
        renderApi.renderAll();
        return;
      }
      const index = filtered.findIndex((photo) => photo.path === currentPath);
      // A just-tagged photo has left the unsorted list: the following photo now
      // sits at its old index, so "next" needs no step and "previous" one step.
      const base = index >= 0
        ? index + delta
        : Math.min(state.currentIndex, filtered.length) + (delta > 0 ? 0 : -1);
      state.currentIndex = ((base % filtered.length) + filtered.length) % filtered.length;
      renderApi.renderAll();
    };

    if (elements.prevBtn) {
      elements.prevBtn.addEventListener("click", () => stepPhoto(-1));
    }

    if (elements.nextBtn) {
      elements.nextBtn.addEventListener("click", () => stepPhoto(1));
    }

    if (elements.notesEl) {
      elements.notesEl.addEventListener("input", () => {
        const current = photosApi.getCurrentPhoto();
        if (!current) return;
        current.notes = elements.notesEl.value;
        ioApi.scheduleAutosave();
      });
    }

    window.addEventListener("keydown", (event) => {
      const target = event.target;
      const isInput = target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement || target?.tagName === "SELECT";
      if (isInput) return;
      if (event.key.toLowerCase() === "a") {
        event.preventDefault();
        elements.prevBtn?.click();
      } else if (event.key.toLowerCase() === "d") {
        event.preventDefault();
        elements.nextBtn?.click();
      }
    });

    if (elements.saveLogBtn) {
      elements.saveLogBtn.addEventListener("click", async () => {
        try {
          const result = await debug.saveLog({
            suggestedName: `photosorter-log-${new Date().toISOString().replace(/[:.]/g, "-")}.txt`,
            dirHandle: state.projectHandle || null,
          });
          setStatus(tf("status_log_saved", "Saved log ({location}): {filename}", result));
        } catch (err) {
          setStatus(tf("status_log_save_failed", "Log save failed: {error}", { error: err.message || err }));
        }
      });
    }

    const flushAutosaveSafely = () => {
      Promise.resolve(ioApi.flushAutosave?.()).catch((err) => {
        debug.logLine("error", `Autosave flush failed: ${err?.message || err}`);
      });
    };

    window.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden") {
        flushAutosaveSafely();
      }
    });
    window.addEventListener("pagehide", () => {
      flushAutosaveSafely();
    });
    window.addEventListener("beforeunload", (event) => {
      if (!runtime.hasUnsavedChanges) return;
      event.preventDefault();
      event.returnValue = "";
    });

    return {
      ensureFsAccess,
      enableActions,
      setFirstRunVisible,
    };
  };

  window.AutoBerichtPhotoSorterBindEvents = { bind };
})();
