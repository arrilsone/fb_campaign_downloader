// ============================================
// Config
// ============================================
const CampaignExporterConfig = {
  VERSION: "2026.04.08",
  API_VERSION: "v23.0",
  API_URL: "https://adsmanager-graph.facebook.com/v23.0/",
  BATCH_SIZE: 40,
  BATCH_DELAY_MS: 600,
};

// ============================================
// FB API (same pattern as autorules script)
// ============================================
class CampFbApi {
  apiUrl = CampaignExporterConfig.API_URL;

  async getRequest(path, qs = null, token = null) {
    token = token ?? __accessToken;
    let finalUrl = path.startsWith("http") ? path : this.apiUrl + path;
    const hasAccessToken = finalUrl.includes("access_token=");
    if (!hasAccessToken) {
      qs = qs != null ? `${qs}&access_token=${token}` : `access_token=${token}`;
      const separator = finalUrl.includes("?") ? "&" : "?";
      finalUrl = `${finalUrl}${separator}${qs}`;
    } else if (qs) {
      finalUrl = `${finalUrl}&${qs}`;
    }
    const f = await fetch(finalUrl, {
      headers: {
        accept: "*/*",
        "accept-language": "en-US,en;q=0.9",
        "cache-control": "max-age=0",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
      },
      referrer: "https://business.facebook.com/",
      referrerPolicy: "origin-when-cross-origin",
      body: null,
      method: "GET",
      mode: "cors",
      credentials: "include",
    });
    return await f.json();
  }

  async getAllPages(path, qs, token = null) {
    let items = [];
    let page = await this.getRequest(path, qs, token);
    if (!page.data) return items;
    items = items.concat(page.data);
    while (page.paging && page.paging.next) {
      page = await this.getRequest(page.paging.next, null, token);
      items = items.concat(page.data || []);
    }
    return items;
  }
}

// ============================================
// Data fetcher
// ============================================
class CampaignFetcher {
  constructor() {
    this.api = new CampFbApi();
  }

  async getAccountId() {
    try {
      return require("BusinessUnifiedNavigationContext").adAccountID;
    } catch (e) {
      return null;
    }
  }

  async getCampaigns(accountId) {
    return await this.api.getAllPages(
      `act_${accountId}/campaigns`,
      "fields=id,name,status,objective,daily_budget,lifetime_budget,start_time,stop_time,bid_strategy&limit=100"
    );
  }

  async getAdsets(campaignId) {
    return await this.api.getAllPages(
      `${campaignId}/adsets`,
      "fields=id,name,status,daily_budget,lifetime_budget,start_time,end_time,bid_strategy,bid_amount,optimization_goal,billing_event,targeting,pacing_type,destination_type&limit=100"
    );
  }

  async getAds(adsetId) {
    return await this.api.getAllPages(
      `${adsetId}/ads`,
      "fields=id,name,status,creative{id,name,title,body,link_url,image_url,video_id,call_to_action,object_story_spec,instagram_actor_id,object_type}&limit=100"
    );
  }
}

// ============================================
// Excel builder (uses SheetJS via CDN)
// ============================================
class ExcelBuilder {
  LEVEL_COLORS = {
    Campaign: "FFF2CC",
    Adset:    "DDEEFF",
    Ad:       "E8F5E9",
  };

  HEADERS = [
    "Рівень", "ID", "Назва", "Статус",
    "Ціль (Objective)", "Бюджет тип", "Бюджет сума ($)", "Bid Strategy",
    "Optimization Goal", "Billing Event", "Bid Amount ($)",
    "Дата старту", "Дата кінця",
    "Гео (Countries)", "Вік від", "Вік до", "Стать",
    "Інтереси", "Custom Audiences", "Excluded Audiences",
    "Плейсменти (платформи)", "Плейсменти (позиції)",
    "Текст (Body)", "Заголовок (Title)", "URL посилання",
    "Call to Action", "Тип креативу", "Instagram Actor ID", "Page ID",
  ];

  formatBudget(obj) {
    if (obj.daily_budget) return { type: "Daily", amount: (parseInt(obj.daily_budget) / 100).toFixed(2) };
    if (obj.lifetime_budget) return { type: "Lifetime", amount: (parseInt(obj.lifetime_budget) / 100).toFixed(2) };
    return { type: "", amount: "" };
  }

  parseTargeting(targeting) {
    if (!targeting) return {};
    const geo = targeting.geo_locations?.countries?.join(", ") || "";
    const ageMin = targeting.age_min || "";
    const ageMax = targeting.age_max || "";
    const genders = targeting.genders
      ? targeting.genders.map(g => g === 1 ? "Male" : "Female").join(", ")
      : "All";
    const interests = (targeting.flexible_spec || [])
      .flatMap(spec => Object.values(spec).flat())
      .map(i => i.name || i.id)
      .join(", ");
    const customAudiences = (targeting.custom_audiences || []).map(a => a.name || a.id).join(", ");
    const excludedAudiences = (targeting.excluded_custom_audiences || []).map(a => a.name || a.id).join(", ");
    const publisherPlatforms = (targeting.publisher_platforms || []).join(", ");
    const positionKeys = ["facebook_positions", "instagram_positions", "audience_network_positions", "messenger_positions"];
    const positions = positionKeys
      .flatMap(k => (targeting[k] || []).map(p => `${k.replace("_positions", "")}:${p}`))
      .join(", ");
    return { geo, ageMin, ageMax, genders, interests, customAudiences, excludedAudiences, publisherPlatforms, positions };
  }

  parseCreative(creative) {
    if (!creative) return {};
    const spec = creative.object_story_spec;
    const pageId = spec?.page_id || "";
    const linkData = spec?.link_data || spec?.video_data || {};
    const body = linkData.message || creative.body || "";
    const title = linkData.name || creative.title || "";
    const url = linkData.link || creative.link_url || "";
    const cta = linkData.call_to_action?.type || creative.call_to_action?.type || "";
    const type = (creative.video_id || spec?.video_data) ? "Video" : "Image";
    const igActorId = creative.instagram_actor_id || spec?.instagram_actor_id || "";
    return { body, title, url, cta, type, igActorId, pageId };
  }

  buildRows(campaigns) {
    const rows = [this.HEADERS];

    campaigns.forEach(campaign => {
      const b = this.formatBudget(campaign);
      rows.push([
        "Campaign", campaign.id, campaign.name, campaign.status,
        campaign.objective || "", b.type, b.amount, campaign.bid_strategy || "",
        "", "", "",
        campaign.start_time ? campaign.start_time.split("T")[0] : "",
        campaign.stop_time ? campaign.stop_time.split("T")[0] : "",
        "", "", "", "", "", "", "", "", "",
        "", "", "", "", "", "", "",
      ]);

      (campaign.adsets || []).forEach(adset => {
        const t = this.parseTargeting(adset.targeting);
        const ab = this.formatBudget(adset);
        rows.push([
          "Adset", adset.id, adset.name, adset.status,
          "", ab.type, ab.amount, adset.bid_strategy || "",
          adset.optimization_goal || "", adset.billing_event || "",
          adset.bid_amount ? (parseInt(adset.bid_amount) / 100).toFixed(2) : "",
          adset.start_time ? adset.start_time.split("T")[0] : "",
          adset.end_time ? adset.end_time.split("T")[0] : "",
          t.geo, t.ageMin, t.ageMax, t.genders,
          t.interests, t.customAudiences, t.excludedAudiences,
          t.publisherPlatforms, t.positions,
          "", "", "", "", "", "", "",
        ]);

        (adset.ads || []).forEach(ad => {
          const c = this.parseCreative(ad.creative);
          rows.push([
            "Ad", ad.id, ad.name, ad.status,
            "", "", "", "",
            "", "", "",
            "", "",
            "", "", "", "", "", "", "", "", "",
            c.body, c.title, c.url, c.cta, c.type, c.igActorId, c.pageId,
          ]);
        });
      });
    });

    return rows;
  }

  async downloadExcel(rows, filename) {
    if (!window.XLSX) {
      await new Promise((resolve, reject) => {
        const script = document.createElement("script");
        script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
        script.onload = resolve;
        script.onerror = reject;
        document.head.appendChild(script);
      });
    }

    const wb = window.XLSX.utils.book_new();
    const ws = window.XLSX.utils.aoa_to_sheet(rows);

    ws["!cols"] = [
      { wch: 12 }, { wch: 20 }, { wch: 36 }, { wch: 12 },
      { wch: 22 }, { wch: 12 }, { wch: 14 }, { wch: 20 },
      { wch: 22 }, { wch: 18 }, { wch: 14 },
      { wch: 14 }, { wch: 14 },
      { wch: 22 }, { wch: 8 }, { wch: 8 }, { wch: 10 },
      { wch: 42 }, { wch: 30 }, { wch: 30 },
      { wch: 30 }, { wch: 42 },
      { wch: 50 }, { wch: 30 }, { wch: 42 },
      { wch: 18 }, { wch: 12 }, { wch: 22 }, { wch: 20 },
    ];

    const levelColors = this.LEVEL_COLORS;
    rows.forEach((row, rowIndex) => {
      if (rowIndex === 0) {
        row.forEach((_, colIndex) => {
          const cell = window.XLSX.utils.encode_cell({ r: 0, c: colIndex });
          if (!ws[cell]) return;
          ws[cell].s = {
            fill: { fgColor: { rgb: "1877F2" } },
            font: { name: "Arial", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
            alignment: { horizontal: "center", vertical: "center" },
          };
        });
        return;
      }
      const level = row[0];
      const color = levelColors[level];
      if (!color) return;
      row.forEach((_, colIndex) => {
        const cell = window.XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
        if (!ws[cell]) return;
        ws[cell].s = {
          fill: { fgColor: { rgb: color } },
          font: { name: "Arial", sz: 10 },
          alignment: { vertical: "top", wrapText: true },
        };
      });
    });

    window.XLSX.utils.book_append_sheet(wb, ws, "Campaign Export");
    window.XLSX.writeFile(wb, filename);
  }
}

// ============================================
// UI
// ============================================
class CampaignExporterUI {
  constructor() {
    this.div = null;
    this.logArea = null;
    this.fetcher = new CampaignFetcher();
    this.builder = new ExcelBuilder();
    this.accountId = null;
    this.campaigns = [];
  }

  log(message, type = "info") {
    if (!this.logArea) return;
    const entry = document.createElement("div");
    entry.textContent = `[${new Date().toLocaleTimeString()}] ${message}`;
    if (type === "error") entry.style.color = "red";
    else if (type === "success") entry.style.color = "green";
    else if (type === "warning") entry.style.color = "orange";
    this.logArea.appendChild(entry);
    this.logArea.scrollTop = this.logArea.scrollHeight;
  }

  createButton(text, color = "#1877F2") {
    const btn = document.createElement("button");
    btn.textContent = text;
    Object.assign(btn.style, {
      padding: "10px 16px",
      backgroundColor: color,
      color: "white",
      border: "none",
      borderRadius: "6px",
      cursor: "pointer",
      fontSize: "14px",
      fontWeight: "bold",
      width: "100%",
      marginTop: "10px",
    });
    return btn;
  }

  async show() {
    // Overlay backdrop
    const overlay = document.createElement("div");
    Object.assign(overlay.style, {
      position: "fixed", top: "0", left: "0", width: "100%", height: "100%",
      backgroundColor: "rgba(0,0,0,0.4)", zIndex: "99998",
    });
    document.body.appendChild(overlay);

    // Main dialog
    const div = document.createElement("div");
    this.div = div;
    Object.assign(div.style, {
      position: "fixed",
      top: "50%", left: "50%",
      transform: "translate(-50%, -50%)",
      width: "500px",
      maxHeight: "88vh",
      overflowY: "auto",
      backgroundColor: "#fff",
      zIndex: "99999",
      display: "flex",
      flexDirection: "column",
      alignItems: "stretch",
      padding: "24px",
      boxSizing: "border-box",
      borderRadius: "14px",
      boxShadow: "0 10px 40px rgba(0,0,0,0.3)",
      fontFamily: "Arial, sans-serif",
    });

    const closeAll = () => {
      if (div.parentNode) document.body.removeChild(div);
      if (overlay.parentNode) document.body.removeChild(overlay);
    };
    overlay.onclick = closeAll;

    // Header
    const header = document.createElement("div");
    Object.assign(header.style, { display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "16px" });
    const title = document.createElement("div");
    title.innerHTML = `<span style="font-size:20px;font-weight:bold;color:#1877F2">📊 Campaign Exporter</span><br><span style="font-size:11px;color:#888">v${CampaignExporterConfig.VERSION}</span>`;
    const closeBtn = document.createElement("button");
    closeBtn.textContent = "✕";
    Object.assign(closeBtn.style, { border: "none", background: "none", fontSize: "20px", cursor: "pointer", color: "#999" });
    closeBtn.onclick = closeAll;
    header.appendChild(title);
    header.appendChild(closeBtn);
    div.appendChild(header);

    // Account badge
    const accountBadge = document.createElement("div");
    Object.assign(accountBadge.style, {
      backgroundColor: "#f0f2f5", borderRadius: "6px", padding: "8px 12px",
      fontSize: "13px", color: "#444", marginBottom: "14px",
    });
    accountBadge.textContent = "⏳ Визначення акаунту...";
    div.appendChild(accountBadge);

    // Campaign select label
    const campLabel = document.createElement("div");
    campLabel.textContent = "Виберіть кампанії:";
    Object.assign(campLabel.style, { fontSize: "13px", fontWeight: "bold", marginBottom: "6px", color: "#222" });
    div.appendChild(campLabel);

    // Search input
    const searchInput = document.createElement("input");
    searchInput.type = "text";
    searchInput.placeholder = "Пошук кампанії...";
    Object.assign(searchInput.style, {
      width: "100%", padding: "7px 10px", borderRadius: "6px",
      border: "1px solid #ccc", fontSize: "13px", boxSizing: "border-box",
      marginBottom: "6px",
    });
    div.appendChild(searchInput);

    // Campaign multi-select
    const campSelect = document.createElement("select");
    campSelect.id = "campExportSelect";
    campSelect.multiple = true;
    Object.assign(campSelect.style, {
      width: "100%", padding: "6px", borderRadius: "6px",
      border: "1px solid #ccc", fontSize: "13px",
      minHeight: "180px", boxSizing: "border-box",
    });
    div.appendChild(campSelect);

    // Select all row
    const saRow = document.createElement("div");
    Object.assign(saRow.style, { display: "flex", alignItems: "center", marginTop: "6px", gap: "6px" });
    const saCheck = document.createElement("input");
    saCheck.type = "checkbox";
    const saLabel = document.createElement("label");
    saLabel.textContent = "Вибрати всі";
    Object.assign(saLabel.style, { fontSize: "12px", color: "#555", cursor: "pointer" });
    saRow.appendChild(saCheck);
    saRow.appendChild(saLabel);
    div.appendChild(saRow);

    saCheck.onchange = () => {
      Array.from(campSelect.options).forEach(opt => opt.selected = saCheck.checked);
    };

    searchInput.oninput = () => {
      const q = searchInput.value.toLowerCase();
      Array.from(campSelect.options).forEach(opt => {
        opt.style.display = opt.textContent.toLowerCase().includes(q) ? "" : "none";
      });
    };

    // Export button
    const exportBtn = this.createButton("⬇️ Експортувати в Excel");
    div.appendChild(exportBtn);

    // Log
    const logLabel = document.createElement("div");
    logLabel.textContent = "Лог:";
    Object.assign(logLabel.style, { fontSize: "12px", fontWeight: "bold", marginTop: "16px", marginBottom: "4px", color: "#555" });
    div.appendChild(logLabel);

    this.logArea = document.createElement("div");
    Object.assign(this.logArea.style, {
      width: "100%", height: "130px", overflowY: "auto",
      backgroundColor: "#f8f9fa", border: "1px solid #e0e0e0",
      borderRadius: "6px", padding: "8px", boxSizing: "border-box",
      fontSize: "11px", fontFamily: "monospace", lineHeight: "1.5",
    });
    div.appendChild(this.logArea);

    document.body.appendChild(div);

    // Load data
    try {
      this.accountId = await this.fetcher.getAccountId();
      if (!this.accountId) {
        accountBadge.textContent = "❌ Акаунт не визначено. Відкрийте Ads Manager.";
        accountBadge.style.color = "red";
        this.log("Не вдалося визначити акаунт.", "error");
        return;
      }

      accountBadge.textContent = `✅ Акаунт: act_${this.accountId}`;
      accountBadge.style.color = "#1877F2";
      this.log(`Завантаження кампаній для act_${this.accountId}...`);

      this.campaigns = await this.fetcher.getCampaigns(this.accountId);

      // Populate select
      campSelect.innerHTML = "";
      this.campaigns.forEach(c => {
        const opt = document.createElement("option");
        opt.value = c.id;
        const statusIcon = c.status === "ACTIVE" ? "🟢" : c.status === "PAUSED" ? "🟡" : "🔴";
        opt.textContent = `${statusIcon} ${c.name}`;
        campSelect.appendChild(opt);
      });

      this.log(`✅ Завантажено ${this.campaigns.length} кампаній.`, "success");
    } catch (err) {
      this.log(`Помилка: ${err.message || err}`, "error");
    }

    // Export handler
    exportBtn.onclick = async () => {
      const selectedIds = Array.from(campSelect.selectedOptions).map(o => o.value);
      if (selectedIds.length === 0) {
        alert("Виберіть хоча б одну кампанію.");
        return;
      }

      exportBtn.disabled = true;
      exportBtn.style.opacity = "0.7";
      exportBtn.textContent = "⏳ Завантаження даних...";

      try {
        const selectedCampaigns = this.campaigns.filter(c => selectedIds.includes(c.id));

        for (const campaign of selectedCampaigns) {
          this.log(`📁 Кампанія: "${campaign.name}"`);
          campaign.adsets = await this.fetcher.getAdsets(campaign.id);
          this.log(`  └ ${campaign.adsets.length} адсетів`);

          for (const adset of campaign.adsets) {
            adset.ads = await this.fetcher.getAds(adset.id);
            this.log(`     └ Адсет "${adset.name}": ${adset.ads.length} оголошень`);
          }
        }

        this.log("📊 Формування Excel файлу...");
        const rows = this.builder.buildRows(selectedCampaigns);
        const date = new Date().toISOString().split("T")[0];
        const filename = `campaigns_act_${this.accountId}_${date}.xlsx`;
        await this.builder.downloadExcel(rows, filename);
        this.log(`✅ Файл "${filename}" збережено!`, "success");
      } catch (err) {
        this.log(`❌ Помилка: ${err.message || err}`, "error");
      } finally {
        exportBtn.disabled = false;
        exportBtn.style.opacity = "1";
        exportBtn.textContent = "⬇️ Експортувати в Excel";
      }
    };
  }
}

// ============================================
// Run
// ============================================
(async () => {
  const ui = new CampaignExporterUI();
  await ui.show();
})();
