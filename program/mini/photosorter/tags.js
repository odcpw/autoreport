(() => {
  const isUnsortedLabel = (value) => String(value || "").trim().toLowerCase() === "unsorted";

  const normalizeIncomingOptions = (options) => {
    if (!options) return {};
    const mapped = { ...options };
    if (!mapped.report && mapped.bericht) mapped.report = mapped.bericht;
    if (!mapped.training && mapped.seminar) mapped.training = mapped.seminar;
    if (!mapped.observations && mapped.topic) mapped.observations = mapped.topic;
    return mapped;
  };

  const normalizeTagOption = (option) => {
    if (!option) return null;
    if (typeof option === "string") {
      if (isUnsortedLabel(option)) return null;
      return { value: option, label: option };
    }
    if (typeof option === "object") {
      const value = option.value || option.label;
      if (!value) return null;
      if (isUnsortedLabel(value)) return null;
      return { value, label: option.label || value };
    }
    return null;
  };

  const isNumericTag = (value) => /^\d+(?:\.\d+)*$/.test(value);
  const getSortLocale = () => window.document?.documentElement?.getAttribute?.("lang") || "de";

  const compareNumericTags = (a, b) => {
    const left = String(a.value || a.label || "");
    const right = String(b.value || b.label || "");
    const leftIsNum = isNumericTag(left);
    const rightIsNum = isNumericTag(right);
    if (leftIsNum && rightIsNum) {
      const leftParts = left.split(".").map((part) => Number(part));
      const rightParts = right.split(".").map((part) => Number(part));
      const max = Math.max(leftParts.length, rightParts.length);
      for (let i = 0; i < max; i += 1) {
        const l = leftParts[i] ?? -1;
        const r = rightParts[i] ?? -1;
        if (l !== r) return l - r;
      }
      return 0;
    }
    if (leftIsNum) return -1;
    if (rightIsNum) return 1;
    return left.localeCompare(right, getSortLocale(), { numeric: true });
  };

  const sortOptionsForGroup = (group, options) => {
    const list = [...options];
    if (group === "report") {
      return list.sort(compareNumericTags);
    }
    const locale = getSortLocale();
    return list.sort((a, b) => String(a.label || a.value || "")
      .localeCompare(String(b.label || b.value || ""), locale, { numeric: true }));
  };

  const dedupeOptions = (options) => {
    const seen = new Set();
    return options.filter((opt) => {
      const key = opt.value;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  };

  const buildReportTagOptionsFromProject = project => {
    const locale = project?.meta?.locale || getSortLocale();
    return Array.from({ length: 10 }, (_, i) => {
      const value = String(i + 1);
      const title = project?.asaV2?.chapters?.find(ch => ch.id === i + 1)?.title;
      const label = window.AutoBerichtState?.formatChapterLabel({ id: value, title }, locale);
      return { value, label: label || value };
    });
  };

  const normalizeTagOptions = (options) => {
    const incoming = normalizeIncomingOptions(options);
    return {
      report: buildReportTagOptionsFromProject(),
      observations: (incoming.observations || []).map(normalizeTagOption).filter(Boolean),
      training: (incoming.training || []).map(normalizeTagOption).filter(Boolean),
    };
  };

  const normalizePhotoTags = (tags) => {
    const incoming = normalizeIncomingOptions(tags || {});
    const sanitize = (list) => Array.from(list || []).filter((value) => !isUnsortedLabel(value));
    return {
      report: sanitize(incoming.report),
      observations: sanitize(incoming.observations),
      training: sanitize(incoming.training),
    };
  };

  const ensureTagOptions = (options) => {
    const normalized = normalizeTagOptions(options);
    normalized.report = sortOptionsForGroup("report", dedupeOptions(normalized.report));
    normalized.observations = sortOptionsForGroup("observations", dedupeOptions(normalized.observations));
    normalized.training = sortOptionsForGroup("training", dedupeOptions(normalized.training));
    return normalized;
  };

  const createEmptyTagOptions = () => ensureTagOptions({});
  const EMPTY_TAG_OPTIONS = createEmptyTagOptions();

  window.AutoBerichtPhotoSorterTags = {
    isUnsortedLabel,
    normalizeIncomingOptions,
    normalizeTagOptions,
    normalizePhotoTags,
    ensureTagOptions,
    buildReportTagOptionsFromProject,
    sortOptionsForGroup,
    dedupeOptions,
    createEmptyTagOptions,
    EMPTY_TAG_OPTIONS,
  };
})();
