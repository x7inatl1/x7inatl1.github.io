const fallbackData = {
  profile: {
    name: { zh: "徐天蓝", en: "Tina", de: "Tina" },
    headline: { zh: "你好，很高兴认识你", en: "Hello, nice to meet you", de: "Hallo, schoen dich kennenzulernen" },
    summary: {
      zh: "这里可以写你的个人简介，比如研究方向、职业目标、擅长领域和个人特点。",
      en: "Write a short bio here, such as your focus areas, goals, strengths, and personality.",
      de: "Hier kannst du dich kurz vorstellen, zum Beispiel mit deinen Schwerpunkten, Zielen und Staerken."
    },
    location: { zh: "中国，上海", en: "Shanghai, China", de: "Shanghai, China" },
    email: "hello@example.com",
    photo: "assets/profile-placeholder.svg"
  },
  uiText: {
    siteTitle: { zh: "自我介绍", en: "Personal Profile", de: "Persoenliches Profil" },
    langZh: { zh: "中文", en: "Chinese", de: "Chinesisch" },
    langEn: { zh: "English", en: "English", de: "Englisch" },
    langDe: { zh: "Deutsch", en: "German", de: "Deutsch" },
    emailLabel: { zh: "邮箱", en: "Email", de: "E-Mail" },
    locationLabel: { zh: "所在地", en: "Location", de: "Ort" },
    educationTitle: { zh: "教育经历", en: "Education", de: "Ausbildung" },
    hobbiesTitle: { zh: "爱好", en: "Hobbies", de: "Hobbys" },
    aboutTitle: { zh: "关于我", en: "About Me", de: "Ueber mich" },
    statusBanner: {
      zh: "当前是备用预览数据。若你在 VSCode 中看到内容异常，建议用浏览器直接打开 index.html，或在项目目录运行 python3 -m http.server 8000 后访问 http://127.0.0.1:8000。",
      en: "You are viewing fallback preview data. If VSCode preview does not load correctly, open index.html in a browser or run python3 -m http.server 8000 and visit http://127.0.0.1:8000.",
      de: "Du siehst gerade Ersatzdaten. Wenn die VSCode-Vorschau nicht korrekt laedt, oeffne index.html direkt im Browser oder starte python3 -m http.server 8000 und rufe http://127.0.0.1:8000 auf."
    }
  },
  education: [
    {
      period: { zh: "2020 - 2024", en: "2020 - 2024", de: "2020 - 2024" },
      school: { zh: "某某大学", en: "Example University", de: "Beispieluniversitaet" },
      degree: { zh: "计算机科学与技术 本科", en: "B.Sc. in Computer Science", de: "Bachelor in Informatik" },
      description: {
        zh: "主修前端开发、数据结构与人工智能基础。",
        en: "Focused on front-end development, data structures, and AI fundamentals.",
        de: "Schwerpunkte waren Frontend-Entwicklung, Datenstrukturen und Grundlagen der KI."
      }
    }
  ],
  hobbies: [
    { text: { zh: "摄影", en: "Photography", de: "Fotografie" } },
    { text: { zh: "旅行", en: "Travel", de: "Reisen" } }
  ],
  about: [
    {
      title: { zh: "个人特点", en: "Strengths", de: "Staerken" },
      content: {
        zh: "做事细致，重视体验，喜欢把内容组织得清晰易读。",
        en: "Detail-oriented, user-focused, and strong at organizing information clearly.",
        de: "Ich arbeite strukturiert, achte auf Nutzererlebnisse und bereite Inhalte klar auf."
      }
    }
  ]
};

const data = window.PORTFOLIO_DATA || fallbackData;
let currentLang = "zh";

function textByLang(item) {
  return item?.[currentLang] || item?.zh || item?.en || item?.de || "";
}

function renderStatusBanner() {
  const banner = document.getElementById("status-banner");
  if (window.PORTFOLIO_DATA) {
    banner.hidden = true;
    return;
  }
  banner.hidden = false;
  banner.textContent = textByLang(data.uiText.statusBanner);
}

function renderStaticLabels() {
  document.querySelectorAll("[data-i18n]").forEach((node) => {
    const key = node.dataset.i18n;
    node.textContent = textByLang(data.uiText[key]);
  });
  document.querySelector('[data-lang="zh"]').textContent = textByLang(data.uiText.langZh);
  document.querySelector('[data-lang="en"]').textContent = textByLang(data.uiText.langEn);
  document.querySelector('[data-lang="de"]').textContent = textByLang(data.uiText.langDe);
  document.documentElement.lang = currentLang === "zh" ? "zh-CN" : currentLang;
  document.title = textByLang(data.uiText.siteTitle);
}

function renderProfile() {
  const profile = data.profile;
  const photo = document.getElementById("profile-photo");
  const photoPath = profile.photo || "assets/profile-placeholder.svg";
  photo.src = photoPath;
  photo.alt = currentLang === "zh" ? "个人照片" : "Profile Photo";

  document.getElementById("headline").textContent = textByLang(profile.headline);
  document.getElementById("name").textContent = textByLang(profile.name);
  document.getElementById("summary").textContent = textByLang(profile.summary);
  document.getElementById("email").textContent = profile.email || "-";
  document.getElementById("location").textContent = textByLang(profile.location) || "-";
}

function renderEducation() {
  const wrap = document.getElementById("education-list");
  wrap.innerHTML = data.education.map((item) => `
    <article class="timeline-item">
      <div class="item-period">${textByLang(item.period)}</div>
      <div class="item-title">${textByLang(item.school)}</div>
      <div class="item-subtitle">${textByLang(item.degree)}</div>
      <div class="item-subtitle">${textByLang(item.description)}</div>
    </article>
  `).join("");
}

function renderHobbies() {
  const wrap = document.getElementById("hobbies-list");
  wrap.innerHTML = data.hobbies.map((item) => `
    <div class="pill">${textByLang(item.text)}</div>
  `).join("");
}

function renderAbout() {
  const wrap = document.getElementById("about-list");
  wrap.innerHTML = data.about.map((item) => `
    <article class="about-card">
      <h3>${textByLang(item.title)}</h3>
      <p>${textByLang(item.content)}</p>
    </article>
  `).join("");
}

function renderAll() {
  renderStatusBanner();
  renderStaticLabels();
  renderProfile();
  renderEducation();
  renderHobbies();
  renderAbout();
}

document.querySelectorAll(".lang-btn").forEach((button) => {
  button.addEventListener("click", () => {
    currentLang = button.dataset.lang;
    document.querySelectorAll(".lang-btn").forEach((btn) => {
      btn.classList.toggle("active", btn === button);
    });
    renderAll();
  });
});

renderAll();
