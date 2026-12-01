(() => {
  const bind = (ctx, deps) => {
    const {
      renderApi,
      ioApi,
      seeds,
      stateHelpers,
      normalizeHelpers,
      importSelfHandler,
      ensureFsAccess,
      enableActions,
      flushAutosave,
      setFirstRunVisible,
      applyAutoBackup,
    } = deps;
    const { elements, state, runtime, debug, setStatus, i18n } = ctx;
    const { t, tf } = i18n;

    const maybeOpenSettings = (result) => {
      if (result?.source === "empty" && runtime.awaitingLocaleBootstrap) {
        state.selectedChapterId = "__project__";
        if (renderApi?.render) renderApi.render();
      }
    };

    const pickProjectFolder = async () => {
      if (!ensureFsAccess()) return;
      try {
        try {
          runtime.dirHandle = await window.showDirectoryPicker({ mode: "readwrite", id: "autobericht-project" });
        } catch (err) {
          if (!(err instanceof TypeError)) throw err;
          runtime.dirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
        }
        if (ctx.fs?.saveHandle) {
          try {
            await ctx.fs.saveHandle(runtime.dirHandle);
          } catch (err) {
            debug.logLine("warn", `Project folder opened, but its handle could not be remembered: ${err.message || err}`);
          }
        }
        enableActions();
        setStatus(tf("status_selected_folder", "Selected folder: {name}", { name: runtime.dirHandle.name }));
        debug.logLine("info", `Selected folder: ${runtime.dirHandle.name}`);
        if (setFirstRunVisible) setFirstRunVisible(false);
        const result = await ioApi.loadProjectFromFolder();
        if (result?.ok) {
          maybeOpenSettings(result);
          if (applyAutoBackup) applyAutoBackup();
        } else if (setFirstRunVisible) {
          setFirstRunVisible(true);
        }
      } catch (err) {
        setStatus(tf("status_folder_pick_failed", "Folder selection was canceled or failed: {error}", { error: err.message || err }));
        debug.logLine("warn", `Folder pick canceled or failed: ${err.message}`);
      }
    };

    if (elements.pickFolderBtn) {
      elements.pickFolderBtn.addEventListener("click", pickProjectFolder);
    }
    if (elements.firstRunPickBtn) {
      elements.firstRunPickBtn.addEventListener("click", pickProjectFolder);
    }

    if (elements.loadSidecarBtn) {
      elements.loadSidecarBtn.addEventListener("click", async () => {
        if (!runtime.dirHandle) return;
        try {
          const result = await ioApi.loadProjectFromFolder();
          if (result?.ok) {
            maybeOpenSettings(result);
            if (applyAutoBackup) applyAutoBackup();
          }
        } catch (err) {
          setStatus(tf("status_project_load_failed", "Project load failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Project load failed: ${err.message || err}`);
        }
      });
    }

    if (elements.saveSidecarBtn) {
      elements.saveSidecarBtn.addEventListener("click", async () => {
        if (!runtime.dirHandle) return;
        try {
          await ioApi.saveSidecar();
          setStatus(t("status_sidecar_saved"));
          debug.logLine("info", "Saved project_sidecar.json");
        } catch (err) {
          setStatus(tf("status_save_failed", "Save failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Save failed: ${err.message}`);
        }
      });
    }

    if (elements.loadSeedsBtn) {
      elements.loadSeedsBtn.addEventListener("click", async () => {
        if (!runtime.dirHandle) return;
        try {
          state.project = await seeds.loadSeedsForProject({
            dirHandle: runtime.dirHandle,
            getLibraryFileName: () => stateHelpers.getLibraryFileName(state.project.meta || {}),
          });
          normalizeHelpers.ensureProjectMeta(state.project, i18n.setLocale);
          state.selectedChapterId = state.project.chapters[0]?.id || "";
          renderApi.render();
          setStatus(t("status_seed_loaded"));
          debug.logLine("info", "Loaded seed data.");
        } catch (err) {
          setStatus(tf("status_seed_load_failed", "Seed load failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Seed load failed: ${err.message}`);
        }
      });
    }

    if (elements.saveLogBtn) {
      elements.saveLogBtn.addEventListener("click", async () => {
        try {
          const result = await debug.saveLog({
            suggestedName: `mini-editor-log-${new Date().toISOString().replace(/[:.]/g, "-")}.txt`,
            dirHandle: runtime.dirHandle,
          });
          setStatus(tf("status_log_saved", "Saved log ({location}): {filename}", result));
        } catch (err) {
          setStatus(tf("status_log_save_failed", "Log save failed: {error}", { error: err.message || err }));
        }
      });
    }

    const bindFilterGroup = (inputs, key) => {
      if (!inputs || !inputs.length) return;
      inputs.forEach((input) => {
        input.addEventListener("change", () => {
          if (!input.checked) return;
          state.filters[key] = input.value;
          renderApi.renderRows();
        });
      });
    };

    bindFilterGroup(elements.filterAnswerModeEls, "answer");
    bindFilterGroup(elements.filterIncludeModeEls, "include");
    bindFilterGroup(elements.filterDoneModeEls, "done");

    const openSettings = () => {
      if (!elements.settingsModal) return;
      elements.settingsModeratorEl.value = state.project.meta?.moderator || state.project.meta?.author || "";
      elements.settingsModeratorInitialsEl.value = state.project.meta?.moderatorInitials || state.project.meta?.initials || "";
      elements.settingsCoModeratorEl.value = state.project.meta?.coModerator || "";
      elements.settingsCoInitialsEl.value = state.project.meta?.coModeratorInitials || "";
      elements.settingsCompanyEl.value = state.project.meta?.company || "";
      elements.settingsCompanyIdEl.value = state.project.meta?.companyId || "";
      const assessment = window.AutoBerichtAssessmentEditor?.active(state.project);
      elements.settingsLocaleEl.disabled = !!assessment;
      elements.settingsLocaleEl.value = assessment ? state.project.asaV2.language + "-CH" : state.project.meta?.locale || "";
      elements.settingsLocaleEl.title = assessment ? window.AutoBerichtAssessmentEditor.strings(state.project).languageHint : "";
      if (elements.settingsBackupMinutesEl) {
        const minutes = Number(state.project.meta?.autobackupMinutes);
        elements.settingsBackupMinutesEl.value = Number.isFinite(minutes) ? String(minutes) : "30";
      }
      const libraryName = stateHelpers.getLibraryFileName(state.project.meta || {});
      if (elements.settingsLibraryHintEl) {
        elements.settingsLibraryHintEl.textContent = `Library file: ${libraryName} (timestamped backup on generate).`;
      }
      elements.settingsModal.classList.add("is-open");
      elements.settingsModal.setAttribute("aria-hidden", "false");
    };

    const closeSettings = () => {
      if (!elements.settingsModal) return;
      elements.settingsModal.classList.remove("is-open");
      elements.settingsModal.setAttribute("aria-hidden", "true");
    };

    const saveSettings = async () => {
      normalizeHelpers.ensureProjectMeta(state.project, i18n.setLocale);
      state.project.meta.moderator = elements.settingsModeratorEl.value.trim();
      state.project.meta.moderatorInitials = elements.settingsModeratorInitialsEl.value.trim();
      state.project.meta.coModerator = elements.settingsCoModeratorEl.value.trim();
      state.project.meta.coModeratorInitials = elements.settingsCoInitialsEl.value.trim();
      state.project.meta.author = state.project.meta.moderator; // legacy
      state.project.meta.initials = state.project.meta.moderatorInitials; // legacy
      state.project.meta.company = elements.settingsCompanyEl.value.trim();
      state.project.meta.companyId = elements.settingsCompanyIdEl.value.trim();
      state.project.meta.locale = elements.settingsLocaleEl.value || "";
      if (state.project.meta.locale) {
        i18n.setLocale(state.project.meta.locale);
      }
      if (elements.settingsBackupMinutesEl) {
        const raw = Number(elements.settingsBackupMinutesEl.value);
        const minutes = Number.isFinite(raw) ? Math.max(0, Math.floor(raw)) : 30;
        state.project.meta.autobackupMinutes = minutes;
      }
      if (elements.settingsLibraryHintEl) {
        elements.settingsLibraryHintEl.textContent = `Library file: ${stateHelpers.getLibraryFileName(state.project.meta)} (timestamped backup on generate).`;
      }
      if (applyAutoBackup) applyAutoBackup();
      const canBootstrapFromSettings = runtime.awaitingLocaleBootstrap
        && Array.isArray(state.project?.chapters)
        && state.project.chapters.length === 0
        && typeof ioApi.bootstrapProjectFromSeed === "function"
        && !!state.project.meta.locale;
      if (canBootstrapFromSettings) {
        try {
          await ioApi.bootstrapProjectFromSeed(state.project.meta.locale, { deferSave: false });
          setStatus(t("status_settings_library_saved"));
          if (renderApi?.renderRows) renderApi.renderRows();
        } catch (err) {
          setStatus(tf("status_settings_seed_failed", "Settings saved, but language library setup failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Seed bootstrap failed from settings: ${err.message || err}`);
        }
        return;
      }
      if (runtime.dirHandle) {
        try {
          await ioApi.saveSidecar();
          setStatus(t("status_settings_saved"));
          if (renderApi?.renderRows) renderApi.renderRows();
        } catch (err) {
          setStatus(tf("status_settings_sidecar_failed", "Settings saved, but sidecar save failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Sidecar save failed: ${err.message || err}`);
        }
      } else {
        setStatus(t("status_settings_unsaved_sidecar"));
        if (renderApi?.renderRows) renderApi.renderRows();
      }
    };

    if (elements.openSettingsBtn) {
      elements.openSettingsBtn.addEventListener("click", openSettings);
    }
    if (elements.closeSettingsBtn) {
      elements.closeSettingsBtn.addEventListener("click", closeSettings);
    }
    if (elements.settingsBackdrop) {
      elements.settingsBackdrop.addEventListener("click", closeSettings);
    }
    if (elements.saveSettingsBtn) {
      elements.saveSettingsBtn.addEventListener("click", saveSettings);
    }
    if (elements.generateLibraryBtn) {
      elements.generateLibraryBtn.addEventListener("click", async () => {
        try {
          await ioApi.generateLibrary();
        } catch (err) {
          setStatus(tf("status_library_update_failed", "Library update failed: {error}", { error: err.message || err }));
          debug.logLine("error", `Library update failed: ${err.message || err}`);
        }
      });
    }

    if (elements.photoOverlayClose) {
      elements.photoOverlayClose.addEventListener("click", () => {
        renderApi.closePhotoOverlay();
      });
    }
    if (elements.photoOverlayCloseBtn) {
      elements.photoOverlayCloseBtn.addEventListener("click", () => {
        renderApi.closePhotoOverlay();
      });
    }
    if (elements.photoOverlayPrevBtn) {
      elements.photoOverlayPrevBtn.addEventListener("click", () => {
        renderApi.stepPhotoOverlay(-1);
      });
    }
    if (elements.photoOverlayNextBtn) {
      elements.photoOverlayNextBtn.addEventListener("click", () => {
        renderApi.stepPhotoOverlay(1);
      });
    }
    if (elements.checklistOverlayClose) {
      elements.checklistOverlayClose.addEventListener("click", () => {
        renderApi.closeChecklistOverlay();
      });
    }
    if (elements.checklistOverlayCloseBtn) {
      elements.checklistOverlayCloseBtn.addEventListener("click", () => {
        renderApi.closeChecklistOverlay();
      });
    }
    if (elements.chapterPreviewBackdrop) {
      elements.chapterPreviewBackdrop.addEventListener("click", () => {
        renderApi.closeChapterPreview();
      });
    }
    if (elements.chapterPreviewCloseBtn) {
      elements.chapterPreviewCloseBtn.addEventListener("click", () => {
        renderApi.closeChapterPreview();
      });
    }
    if (elements.observationsOrganizeBackdrop) {
      elements.observationsOrganizeBackdrop.addEventListener("click", () => {
        if (renderApi.closeObservationsOrganizer) renderApi.closeObservationsOrganizer();
      });
    }
    if (elements.observationsOrganizeCloseBtn) {
      elements.observationsOrganizeCloseBtn.addEventListener("click", () => {
        if (renderApi.closeObservationsOrganizer) renderApi.closeObservationsOrganizer();
      });
    }
    if (elements.observationsOrganizeCancelBtn) {
      elements.observationsOrganizeCancelBtn.addEventListener("click", () => {
        if (renderApi.closeObservationsOrganizer) renderApi.closeObservationsOrganizer();
      });
    }
    if (elements.observationsOrganizeResetBtn) {
      elements.observationsOrganizeResetBtn.addEventListener("click", () => {
        if (renderApi.resetObservationsOrganizer) renderApi.resetObservationsOrganizer();
      });
    }
    if (elements.observationsOrganizeApplyBtn) {
      elements.observationsOrganizeApplyBtn.addEventListener("click", () => {
        if (renderApi.applyObservationsOrganizer) renderApi.applyObservationsOrganizer();
      });
    }
    if (elements.observationsOrganizeSearchEl) {
      elements.observationsOrganizeSearchEl.addEventListener("input", () => {
        if (renderApi.setObservationsOrganizerSearch) {
          renderApi.setObservationsOrganizerSearch(elements.observationsOrganizeSearchEl.value || "");
        }
      });
    }
    document.addEventListener("keydown", (event) => {
      if (!elements.photoOverlayEl || !elements.photoOverlayEl.classList.contains("is-open")) return;
      if (event.target && ["INPUT", "TEXTAREA"].includes(event.target.tagName)) return;
      if (event.key === "Escape") renderApi.closePhotoOverlay();
      if (event.key === "a" || event.key === "A") renderApi.stepPhotoOverlay(-1);
      if (event.key === "d" || event.key === "D") renderApi.stepPhotoOverlay(1);
    });
    document.addEventListener("keydown", (event) => {
      if (!elements.checklistOverlayEl || !elements.checklistOverlayEl.classList.contains("is-open")) return;
      if (event.key === "Escape") renderApi.closeChecklistOverlay();
    });
    document.addEventListener("keydown", (event) => {
      if (!elements.chapterPreviewModal || !elements.chapterPreviewModal.classList.contains("is-open")) return;
      if (event.key === "Escape") renderApi.closeChapterPreview();
    });
    document.addEventListener("keydown", (event) => {
      if (!elements.observationsOrganizeModal || !elements.observationsOrganizeModal.classList.contains("is-open")) return;
      if (event.key === "Escape" && renderApi.closeObservationsOrganizer) renderApi.closeObservationsOrganizer();
    });

    const flushAutosaveSafe = (reason) => {
      Promise.resolve(flushAutosave()).catch((err) => {
        debug.logLine("error", `Autosave flush failed (${reason}): ${err.message || err}`);
      });
    };

    window.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden") {
        flushAutosaveSafe("visibilitychange");
      }
    });
    window.addEventListener("pagehide", () => {
      flushAutosaveSafe("pagehide");
    });
    window.addEventListener("beforeunload", (event) => {
      if (!runtime.hasUnsavedChanges) return;
      event.preventDefault();
      event.returnValue = "";
    });

    if (elements.importSelfBtn) {
      elements.importSelfBtn.addEventListener("click", importSelfHandler);
    }
  };

  window.AutoBerichtBindEvents = { bind };
})();
