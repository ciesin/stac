import { createApp, nextTick, markRaw } from "vue";
import Fuse from "fuse.js";
import * as maplibregl from "maplibre-gl";
import workerUrl from "maplibre-gl/dist/maplibre-gl-worker.mjs?worker&url";
import "maplibre-gl/dist/maplibre-gl.css";
import "./style.css";

maplibregl.setWorkerUrl(workerUrl);

createApp({
  data() {
    return {
      items: [], summary: null, page: "home", selectedIndex: null, selectedItem: null,
      query: "", searchField: "all", categoryFilters: [], versionFilters: [],
      resourceTypeFilters: [], publisherFilters: [], providerFilters: [], placeFilters: [], sortBy: "date", resultPage: 1, resultPageSize: 24,
      assetQuery: "", assetSubtype: "", assetSource: "", assetRole: "", assetPage: 1, assetPageSize: 10,
      loading: true, loadError: "", mapInstance: null, mapReady: false, mapStyleReady: false, mapLoadPromise: null, toastMessage: "", toastTimeout: null,
      dateRangeFilter: { start: null, end: null }
    };
  },
  computed: {
    categories() {
      return [...new Set(this.items.map((item) => item.category || "Uncategorized"))].sort((a, b) => a.localeCompare(b));
    },
    resourceTypes() {
      return [...new Set(this.items.map((item) => item.resource_type).filter(Boolean))].sort();
    },
    
    publishers() {
      return [...new Set(
        this.items.flatMap(item => item.publishers || [])
      )].filter(Boolean).sort();
    },

    providers() {
      return [...new Set(
        this.items.flatMap(item => item.providers || [])
      )].filter(Boolean).sort();
    },

    places() {
      return [...new Set(
        this.items.flatMap(item => item.place || [])
      )].filter(Boolean).sort();
    },

     


    totalAssets() { return this.items.reduce((sum, item) => sum + Number(item.asset_count || 0), 0); },
    currentCount() { return this.items.filter((item) => !item.version_status || item.version_status === "unknown" || item.version_status === "current").length; },
    
    categoryCards() {
      return this.categories.map((name) => {
        const rows = this.items.filter(
          (item) => (item.category || "Uncategorized") === name
        );

        return {
          name,
          count: rows.length,

          assets: rows.reduce(
            (sum, item) => sum + Number(item.asset_count || 0),
            0
          ),

          current: rows.filter(
            (item) => !item.version_status || item.version_status === "unknown" || item.version_status === "current"
          ).length,

          preview:
            rows.find((item) => item.description)?.description?.slice(0, 105) || ""
        };
      }).sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

    
    },

    
    
    filteredItems() {
      const needle = this.query.trim();

      const fields = {
        title: ["title"],
        doi: ["dois", "doi"],
        tags: ["keywords", "tags"],
        description: ["description"],
        authors: ["authors"],
        publishers: ["publishers"],
        providers: ["providers"],
        place: ["place"],
        purpose: ["purpose"],
        citation: ["citation"],
        version: ["version"],
      };

      // Select searchable fields
      const selectedFields = this.searchField === "all"
        ? Object.keys(fields)
        : [this.searchField];

      // Build weighted Fuse.js search keys
      const searchKeys = selectedFields.flatMap(field =>
        (fields[field] || []).map(key => ({
          name: key,
          weight: field === "title" ? 3 : 1
        }))
      );

      // Fuzzy search
      let results = this.items;

      if (needle) {
        const fuse = new Fuse(this.items, {
          keys: searchKeys,
          threshold: 0.45,
          distance: 200,
          ignoreLocation: true,
          minMatchCharLength: 2,
          includeScore: true,
          shouldSort: true,
          useExtendedSearch: false
        });

        results = fuse.search(needle).map(result => result.item);
      }

      // Category filters
      if (this.categoryFilters.length) {
        results = results.filter(item =>
          this.categoryFilters.includes(item.category || "Uncategorized")
        );
      }

      // Version filters
      if (this.versionFilters.length) {
        results = results.filter(item => {
          const status = String(item.version_status || "unknown")
            .trim()
            .toLowerCase();

          return this.versionFilters.some(filter =>
            filter.toLowerCase() === status
          );
        });
      }

      // Resource type filters
      if (this.resourceTypeFilters.length) {
        results = results.filter(item =>
          this.resourceTypeFilters.includes(item.resource_type)
        );
      }

      // Publisher filters
      if (this.publisherFilters.length) {
        results = results.filter(item =>
          this.publisherFilters.some(publisher =>
            (item.publishers || []).includes(publisher)
          )
        );
      }

      // Provider filters
      if (this.providerFilters.length) {
        results = results.filter(item =>
          this.providerFilters.some(provider =>
            (item.providers || []).includes(provider)
          )
        );
      }

      // Place filters
      if (this.placeFilters.length) {
        results = results.filter(item =>
          this.placeFilters.some(place =>
            (item.place || []).includes(place)
          )
        );
      }

      // Publication date range
      if (this.dateRangeFilter.start || this.dateRangeFilter.end) {
        results = results.filter(item => {
          const date = this.dateValue(item.publication_date);

          if (!date) return false;

          const start = this.dateRangeFilter.start
            ? this.dateValue(this.dateRangeFilter.start)
            : null;

          const end = this.dateRangeFilter.end
            ? this.dateValue(this.dateRangeFilter.end)
            : null;

          return (!start || date >= start) &&
                (!end || date <= end);
        });
      }

      // Sorting
      if (this.sortBy === "title") {
        results = [...results].sort((a, b) =>
          (a.title || "").localeCompare(b.title || "")
        );
      } else if (this.sortBy === "date") {
        results = [...results].sort((a, b) =>
          this.dateValue(b.publication_date) -
          this.dateValue(a.publication_date)
        );
      } else if (this.sortBy === "assets") {
        results = [...results].sort((a, b) =>
          Number(b.asset_count || 0) -
          Number(a.asset_count || 0)
        );
      }

      return results;
    },


    resultPageCount() { return Math.max(1, Math.ceil(this.filteredItems.length / this.resultPageSize)); },
    pagedItems() { const start = (this.resultPage - 1) * this.resultPageSize; return this.filteredItems.slice(start, start + this.resultPageSize); },
    
    categoryItems() {
      if (!this.categoryFilters.length) return [];

      return this.filteredItems.filter(item =>
        this.categoryFilters.includes(item.category || "Uncategorized")
      );
    },

    categoryAssets() { return this.categoryItems.reduce((sum, item) => sum + Number(item.asset_count || 0), 0); },
    categoryCurrent() {
      return this.categoryItems.filter((item) => {
        const status = String(item.version_status ?? "")
          .trim()
          .toLowerCase();

        return (
          !status ||
          status === "current" ||
          status === "unknown" ||
          status === "not specified"
        );
      }).length;
    },
    categoryTopics() {
      const counts = new Map();
      this.categoryItems.forEach((item) => (item.keywords || item.tags || []).forEach((tag) => counts.set(tag, (counts.get(tag) || 0) + 1)));
      return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).slice(0, 8).map(([tag]) => tag);
    },
    selectedProps() { return this.selectedItem?.properties || {}; },
    versionStatus() { return this.selectedProps["ciesin:version_status"] || this.selectedIndex?.version_status || "unknown"; },
    versionLabel() { return this.versionStatus === "current" ? "Current version" : this.versionStatus === "not_current" ? "Not current" : "Version status not specified"; },
    selectedAssets() {
      return Object.entries(this.selectedItem?.assets || {}).map(([key, asset]) => ({ key, ...asset,
        source: asset["ciesin:source"] || "", subtype: asset["ciesin:asset_subtype"] || "Unclassified",
        roles: Array.isArray(asset.roles) ? asset.roles : [] }));
    },
    assetSubtypes() { return [...new Set(this.selectedAssets.map((asset) => asset.subtype))].sort(); },
    assetSources() { return [...new Set(this.selectedAssets.map((asset) => asset.source).filter(Boolean))].sort(); },
    assetRoles() { return [...new Set(this.selectedAssets.flatMap((asset) => asset.roles).filter(Boolean))].sort(); },
    filteredAssets() {
      const q = this.assetQuery.trim().toLocaleLowerCase();
      return this.selectedAssets.filter((asset) => {
        const text = [asset.title, asset.href, asset.description, asset.type, asset.source, asset.subtype,
          asset["ciesin:source_identifier"], ...(asset.roles || [])].join(" ").toLocaleLowerCase();
        return (!q || text.includes(q)) && (!this.assetSource || asset.source === this.assetSource)
          && (!this.assetSubtype || asset.subtype === this.assetSubtype)
          && (!this.assetRole || asset.roles.includes(this.assetRole));
      });
    },
    assetPageCount() { return Math.max(1, Math.ceil(this.filteredAssets.length / this.assetPageSize)); },
    pagedAssets() { const start = (this.assetPage - 1) * this.assetPageSize; return this.filteredAssets.slice(start, start + this.assetPageSize); },
    bboxCoordinates() {
      const bbox = this.selectedItem?.bbox;

      if (!Array.isArray(bbox)) return null;

      let coordinates;

      if (bbox.length === 4) {
        coordinates = bbox;
      } else if (bbox.length === 6) {
        // STAC 3D bbox: west, south, minZ, east, north, maxZ
        coordinates = [bbox[0], bbox[1], bbox[3], bbox[4]];
      } else {
        return null;
      }

      const values = coordinates.map(Number);

      const [west, south, east, north] = values;

      if (
        !values.every(Number.isFinite) ||
        west < -180 ||
        west > 180 ||
        east < -180 ||
        east > 180 ||
        south < -90 ||
        north > 90 ||
        south >= north ||
        west >= east
      ) {
        return null;
      }

      return [west, south, east, north];
    },

    hasBbox() {
      return this.bboxCoordinates !== null;
    },
    metadataRows() {
      const p = this.selectedProps;
      const rows = [
        ["Category", p["ciesin:category"] || this.selectedIndex?.category],
        ["Resource type", p["ciesin:resource_type"] || this.selectedIndex?.resource_type],
        ["Version status", this.versionLabel], ["Version", p.version || this.selectedIndex?.version],
        ["DOIs", p["ciesin:dois"] || this.selectedIndex?.dois],
        ["Publication date", this.formatPublicationDate(
          p["ciesin:publication_date"] || this.selectedIndex?.publication_date
        )],
        ["Temporal extent", this.coverageLabel], ["Bounding box (W, S, E, N)", this.hasBbox ? this.selectedItem.bbox : ""],
        ["Tags", p["ciesin:tags"] || p.keywords], ["License", p.license],
        // ["Providers", p.providers], 
        ["Authors", p["ciesin:authors"]], 
        ["Publishers", p["ciesin:publishers"]],
        ["Place", p["ciesin:place"]], ["Citation", p["sci:citation"] || this.selectedIndex?.citation],
        ["Purpose", p["ciesin:purpose"] || this.selectedIndex?.purpose],
        // ["Additional resources", p["ciesin:additional_resources"] || this.selectedIndex?.additional_resources],
        ["Metadata sources", p["ciesin:metadata_sources"]], 
        // ["XML metadata location", p["ciesin:inventory_xml_location"]],
      ];
      return rows.map(([label, value]) => ({ label, value: this.valueText(value) })).filter((row) => row.value);
    },
    coverageLabel() {
      const p = this.selectedProps;

      const start =
        p.start_datetime || p["ciesin:temporal_start"];

      const end =
        p.end_datetime || p["ciesin:temporal_end"];

      return this.formatTemporalExtent(start, end);
    },
    selectedCategoryLabel() {
      return this.categoryFilters.join(", ");
    },
    publishers() {
      return [...new Set(
        this.items.flatMap(item => item.publishers || [])
      )].filter(Boolean).sort();
    },

    providers() {
      return [...new Set(
        this.items.flatMap(item => item.providers || [])
      )].filter(Boolean).sort();
    },

    places() {
      return [...new Set(
        this.items.flatMap(item => item.place || [])
      )].filter(Boolean).sort();
    },
    
  },
  watch: {
    query() { this.resultPage = 1; },
    categoryFilters() { this.resultPage = 1; },
    versionFilters() { this.resultPage = 1; },
    resourceTypeFilters() { this.resultPage = 1; },
    publisherFilters() { this.resultPage = 1; },
    providerFilters() { this.resultPage = 1; },
    placeFilters() { this.resultPage = 1; },
    assetQuery() { this.assetPage = 1; }, assetSubtype() { this.assetPage = 1; }, assetSource() { this.assetPage = 1; }, assetRole() { this.assetPage = 1; },
    pagedAssets() { if (this.assetPage > this.assetPageCount) this.assetPage = this.assetPageCount; },
    async selectedItem() {
          if (this.page === "item" && this.selectedItem) {
            this.updateMap();
          }
      },
  },
  async mounted() {
    window.addEventListener("popstate", this.handleLocationChange);

    try {
      const response = await fetch("./stac/items-index.json");
      if (!response.ok) {
        throw new Error(`Could not read catalog index (HTTP ${response.status}).`);
      }

      this.items = await response.json();

      const summaryResponse = await fetch("./stac/summary.json");
      if (summaryResponse.ok) {
        this.summary = await summaryResponse.json();
      }

      // Open a dataset directly when its ID is in the URL.
      const params = new URLSearchParams(window.location.search);
      const itemId = params.get("item");

      if (itemId) {
        const match = this.items.find(
          (item) => String(item.id) === itemId
        );

        if (match) {
          await this.openItem(match, { updateUrl: false });
        } else {
          this.loadError = `Dataset "${itemId}" was not found in the catalog.`;
        }
      }
    } catch (error) {
      this.loadError = `${error.message} Build the STAC data first, then serve this docs folder over HTTP.`;
    } finally {
      this.loading = false;
    }
  },
  beforeUnmount() {
    window.removeEventListener("popstate", this.handleLocationChange);

    if (this.mapInstance) {
      this.mapInstance.remove();
      this.mapInstance = null;
    }
  },
  methods: {

    
    formatTemporalExtent(start, end) {
      if (!start && !end) return "Not specified";

      const format = (value) => {
        if (!value) return "";

        const str = String(value).trim();

        // Year only: 2020
        if (/^\d{4}$/.test(str)) {
          return str;
        }

        // Full date or datetime
        if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
          return this.formatDate(str);
        }

        return str;
      };



      const startDate = format(start);
      const endDate = format(end);

      if (startDate && endDate) {
        return startDate === endDate
          ? startDate
          : `${startDate} – ${endDate}`;
      }

      return startDate || endDate;
    },

    formatPublicationDate(value) {
      if (!value) return "Not specified";

      const text = String(value).trim();

      // Keep year-only values as years.
      if (/^\d{4}$/.test(text)) {
        return text;
      }

      // Handle BCE years.
      if (/^-\d+$/.test(text)) {
        return `${Math.abs(Number(text)).toLocaleString()} BCE`;
      }

      const parsed = new Date(text);

      if (Number.isNaN(parsed.getTime())) {
        return text;
      }

      return new Intl.DateTimeFormat("en-US", {
        year: "numeric",
        month: "long",
        day: "numeric",
        timeZone: "UTC"
      }).format(parsed);
    },

    
    closeSortDropdown() {
      this.$refs.sortDropdown.open = false;
    },
    valueText(value) {
      if (value === null || value === undefined || value === "") return "";
      if (Array.isArray(value)) return value.map((entry) => this.valueText(entry)).filter(Boolean).join("; ");
      if (typeof value === "object") return Object.values(value).map((entry) => this.valueText(entry)).filter(Boolean).join("; ");
      return String(value);
    },
    dateValue(value) { const time = Date.parse(value || ""); return Number.isFinite(time) ? time : 0; },
    formatDate(value) {
      if (!value) return "";

      const match = String(value).match(
        /^(-?\d{1,6})-(\d{2})-(\d{2})/
      );

      if (!match) return String(value);

      const year = Number(match[1]);
      const month = Number(match[2]);
      const day = Number(match[3]);

      const monthNames = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun",
        "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
      ];

      const monthName = monthNames[month - 1];

      if (!monthName || day < 1 || day > 31) {
        return String(value);
      }

      if (year < 0) {
        return `${monthName} ${day}, ${Math.abs(year)} BCE`;
      }

      if (year === 0) {
        return `${monthName} ${day}, 1 BCE`;
      }

      return `${monthName} ${day}, ${year}`;
    },
    formatTemporalExtent(start, end) {
      const formatTemporalValue = (value) => {
        if (value === null || value === undefined || value === "") {
          return null;
        }

        const text = String(value).trim();

        // Preserve BCE and year-only values without JavaScript Date parsing.
        if (/^-\d+$/.test(text)) {
          return `${Math.abs(Number(text)).toLocaleString()} BCE`;
        }

        if (/^\d{1,4}$/.test(text)) {
          return `${Number(text).toLocaleString()} CE`;
        }

        return this.formatDate(text);
      };

      const formattedStart = formatTemporalValue(start);
      const formattedEnd = formatTemporalValue(end);

      if (formattedStart && formattedEnd) {
        if (formattedStart === formattedEnd) {
          return formattedStart;
        }

        return `${formattedStart} – ${formattedEnd}`;
      }

      if (formattedStart) return `From ${formattedStart}`;
      if (formattedEnd) return `Through ${formattedEnd}`;

      return "Not specified";
    },
    formatBytes(value) { const bytes = Number(value); if (!Number.isFinite(bytes)) return ""; if (bytes < 1024) return `${bytes} B`; const units = ["KB", "MB", "GB", "TB"]; let size = bytes / 1024; let unit = 0; while (size >= 1024 && unit < units.length - 1) { size /= 1024; unit++; } return `${size.toFixed(1)} ${units[unit]}`; },
    doiHref(doi) { return `https://doi.org/${String(doi || "").replace(/^https?:\/\/(dx\.)?doi\.org\//i, "")}`; },
    safeHref(value) { try { const url = new URL(value); return ["https:", "http:"].includes(url.protocol) ? url.href : "#"; } catch { return "#"; } },
    categoryDescription(category) {
      const count = this.items.filter(
        (item) => (item.category || "Uncategorized") === category
      ).length;

      return `This collection contains ${count.toLocaleString()} datasets assigned to “${category}” in the CIESIN inventory. Browse the records below to compare descriptions, coverage, version status, and available assets.`;
    },
    openCategory(category) {
      this.categoryFilters = [category];
      this.page = "home";
      this.resultPage = 1;
      window.scrollTo({ top: 0, behavior: "smooth" });
    },
    clearFilters() {
      this.query = '';
      this.searchField = 'all';

      this.categoryFilters = [];
      this.versionFilters = [];
      this.resourceTypeFilters = [];

      this.dateRangeFilter = {
        start: null,
        end: null
      };
    },

    
    goHome() {
      const url = new URL(window.location.href);
      url.searchParams.delete("item");
      window.history.replaceState({}, "", url);

      this.page = "home";
      this.selectedItem = null;
      this.selectedIndex = null;
      this.categoryFilters = [];
      this.versionFilters = [];
      this.resourceTypeFilters = [];
      this.mapReady = false;

      window.scrollTo({ top: 0, behavior: "smooth" });
    },
    itemJsonUrl(index) {
      if (!index?.item_href) return "#";

      const stacBase = new URL("./stac/", window.location.href);
      return new URL(index.item_href, stacBase).href;
    },


    goBack() {
      this.goHome();
    },
    async openItem(index, { updateUrl = true } = {}) {
      this.selectedIndex = index;
      this.selectedItem = null;
      this.page = "item";
      this.assetPage = 1;

      this.assetQuery = "";
      this.assetSubtype = "";
      this.assetSource = "";
      this.assetRole = "";
      this.mapReady = false;

      try {
        const stacBase = new URL("./stac/", window.location.href);

        const itemUrl = new URL(index.item_href, stacBase);

        console.log("Loading STAC item:", itemUrl.href);

        const response = await fetch(itemUrl);
 

        if (!response.ok) {
          throw new Error(`Could not read item record (HTTP ${response.status}): ${itemUrl.href}`);
        }

        this.selectedItem = await response.json();

        // TEMPORARY DEBUG LOGS
        console.log("Loaded STAC item:", this.selectedItem);   

        // Add the dataset ID to the URL without reloading the page.
        if (updateUrl && index.id) {
          const url = new URL(window.location.href);
          url.searchParams.set("item", index.id);

          if (url.href !== window.location.href) {
            window.history.pushState({}, "", url);
          }
        }

        

        window.scrollTo({ top: 0, behavior: "smooth" });
      } catch (error) {
        this.loadError = error.message;
      }
    },
    

        
    
    
    async updateMap() {
      await nextTick();

      const container = document.getElementById("coverage-map");

      if (!container || !this.selectedItem) {
        console.warn("Map container or selected item is missing.");
        return;
      }

      // Create a new map if necessary.
      if (
        !this.mapInstance ||
        this.mapInstance.getContainer() !== container
      ) {
        if (this.mapInstance) {
          this.mapInstance.remove();
          this.mapInstance = null;
        }

        this.mapStyleReady = false;
        this.mapReady = false;

        console.log("Creating map for:", this.selectedItem.id);

        const map = markRaw(
          new maplibregl.Map({
            container,
            style: "https://tiles.openfreemap.org/styles/liberty",
            center: [0, 0],
            zoom: 1,
            attributionControl: true
          })
        );

        this.mapInstance = map;

        map.addControl(
          new maplibregl.NavigationControl({ showCompass: false }),
          "top-right"
        );

        map.on("error", (event) => {
          console.error("MapLibre error:", event.error || event);
        });

        // Wait for the style to load before adding coverage layers.
        map.on("style.load", async () => {
          if (this.mapInstance !== map) return;

          console.log("Map style.load event fired.");

          this.mapStyleReady = true;

          await nextTick();

          this.addCoverageLayers();
          this.paintCoverage();

          map.resize();

          this.mapReady = true;
        });

        return;
      }

      // Existing map.
      const map = this.mapInstance;

      if (!this.mapStyleReady) {
        console.log("Waiting for map style.load event.");
        return;
      }

      this.addCoverageLayers();
      this.paintCoverage();

      map.resize();
      this.mapReady = true;
    },





    
    addCoverageLayers() {
      const map = this.mapInstance;
      if (!map || !this.mapStyleReady) return;

      if (!map.getSource("coverage-box")) {
        map.addSource("coverage-box", {
          type: "geojson",
          data: {
            type: "FeatureCollection",
            features: []
          }
        });
      }

      if (!map.getLayer("coverage-fill")) {
        map.addLayer({
          id: "coverage-fill",
          type: "fill",
          source: "coverage-box",
          paint: {
            "fill-color": "#187a70",
            "fill-opacity": 0.2
          }
        });
      }

      if (!map.getLayer("coverage-outline")) {
        map.addLayer({
          id: "coverage-outline",
          type: "line",
          source: "coverage-box",
          paint: {
            "line-color": "#075b55",
            "line-width": 2.5
          }
        });
      }
    },

    
    paintCoverage() {
      console.log("paintCoverage() called");
      const map = this.mapInstance;
      const item = this.selectedItem;
      const bbox = this.bboxCoordinates;

      console.log("Map exists:", !!map);
      console.log("Style loaded:", this.mapStyleReady);
      console.log("Selected item:", item?.id); 

      if (!map || !this.mapStyleReady) {
        console.warn("Coverage: Map or style is not ready.");
        return;
      }

      this.addCoverageLayers();
 

      const source = map.getSource("coverage-box");
      console.log("Coverage source:", source); 

      
      console.log("Bounding box:", bbox);

      if (!source) {
        console.error("Coverage: GeoJSON source was not created.");
        return;
      }
      

      // Clear previous bounding box.
      if (!item || !bbox) {
        source.setData({
          type: "FeatureCollection",
          features: []
        });
 

        return;
      }

      const [west, south, east, north] = bbox;

      console.log("Drawing bounding box:", {
        id: item.id,
        bbox: bbox
      });

      const feature = {
        type: "Feature",
        properties: {
          id: item.id
        },
        geometry: {
          type: "Polygon",
          coordinates: [[
            [west, south],
            [east, south],
            [east, north],
            [west, north],
            [west, south]
          ]]
        }
      };

      console.log("Feature being added:", feature);

      source.setData({
        type: "FeatureCollection",
        features: [feature]
      });

      // Zoom to the bounding box.
      map.fitBounds(
        [
          [west, south],
          [east, north]
        ],
        {
          padding: 48,
          maxZoom: 10,
          duration: 700
        }
      );

      console.log("Coverage source:", map.getSource("coverage-box"));
      console.log("Coverage layers:", {
        fill: map.getLayer("coverage-fill"),
        outline: map.getLayer("coverage-outline")
      });

      console.log("Map center after fitBounds:", map.getCenter());
      console.log("Map zoom after fitBounds:", map.getZoom());

      map.resize();
    },

    handleLocationChange() {
      const params = new URLSearchParams(window.location.search);
      const itemId = params.get("item");

      if (itemId) {
        const match = this.items.find(
          (item) => String(item.id) === itemId
        );

        if (match) {
          this.openItem(match, { updateUrl: false });
        }
      } else {
        // URL no longer identifies an item: return to the catalog.
        this.page = "home";
        this.selectedItem = null;
        this.selectedIndex = null;
        this.mapReady = false;
      }
    },

    itemShareUrl() {
      if (!this.selectedIndex?.id) return "";

      const url = new URL(window.location.href);
      url.searchParams.set("item", this.selectedIndex.id);

      return url.href;
    },

    async copyItemLink() {
      const url = this.itemShareUrl();

      if (!url) return;

      try {
        await navigator.clipboard.writeText(url);
        this.showToast("Dataset link copied to clipboard.");
      } catch (error) {
        console.error("Could not copy dataset link:", error);
      }
    },

    showToast(message) {
      this.toastMessage = message;

      clearTimeout(this.toastTimeout);

      this.toastTimeout = setTimeout(() => {
        this.toastMessage = "";
      }, 2000);
    },
  },

  
  
}).mount("#app");
