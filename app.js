(function () {
  const STORAGE_KEY = "natan-portfolio-lang";
  const translations = {
    en: {
      skip: "Skip to content",
      navServices: "Services",
      navWork: "Work",
      navProducts: "Products",
      navContact: "Contact",
      hire: "Hire me",
      menu: "Open menu",
      eyebrow: "Available for freelance projects",
      heroTitle: "Landing pages that convert. Spreadsheets that run themselves.",
      heroLead:
        "I am Natan Peres de Oliveira — a freelance web developer, Excel and Google Sheets automation specialist, short-form video editor, and PT-BR e-commerce localization specialist. I ship bilingual work for founders, operators, and marketplace sellers.",
      ctaFiverr: "Hire on Fiverr",
      ctaFreelas: "Hire on 99Freelas",
      heroNote: "Delivery in English and Brazilian Portuguese. Clear scope, fast communication, and files you can actually use.",
      cardTitle: "What I deliver",
      cardLead: "Four focused services, each with a live offer and a working demo.",
      stack1: "Landing pages",
      stack1v: "Sales-ready",
      stack2: "Excel / Sheets",
      stack2v: "Automated",
      stack3: "Short-form video",
      stack3v: "Captioned",
      stack4: "PT-BR listings",
      stack4v: "Localized",
      stat1: "4",
      stat1l: "Specialized services",
      stat2: "3",
      stat2l: "Live interactive demos",
      stat3: "2",
      stat3l: "Working languages",
      stat4: "2",
      stat4l: "Freelance marketplaces",
      servicesTitle: "Services built to sell, report, and scale",
      servicesLead: "Each offer is scoped for a real business outcome, with a direct path to hire.",
      s1t: "Landing pages & sales websites",
      s1d: "Responsive pages with a clear offer, pricing, proof, and a conversion path that works on mobile.",
      s2t: "Excel & Sheets automation",
      s2d: "Dashboards, trackers, and KPI workbooks with formulas, filters, and layouts your team can maintain.",
      s3t: "Short-form video editing",
      s3d: "Reels, TikToks, and YouTube Shorts with pacing, hooks, and dynamic captions that keep people watching.",
      s4t: "PT-BR e-commerce localization",
      s4d: "AliExpress, Alibaba, and Amazon listings rewritten for Brazilian buyers, search, and trust.",
      gig: "Fiverr gig",
      freelas: "99Freelas",
      vinte: "VintePila",
      workTitle: "Featured interactive projects",
      workLead: "Open the live demos. They run in the browser with no install and no account.",
      p1t: "Northstar Analytics",
      p1d: "A complete SaaS landing page with pricing toggle, feature grid, testimonials, FAQ, and mobile navigation.",
      p2t: "Financial KPI dashboard",
      p2d: "Filter revenue, expenses, profit, and margin by period, category, and currency. Edit rows and export CSV.",
      p3t: "Excel KPI report generator",
      p3d: "A documented Python script that builds a formatted multi-sheet workbook with real Excel formulas.",
      openDemo: "Open live demo",
      productsTitle: "Digital products",
      productsLead: "Practical tools for Brazilian operators, plus upcoming guides.",
      kitBadge: "Available now",
      kitTitle: "Kit Controle Financeiro MEI",
      kitLead:
        "A finance control kit for MEI businesses: organize cash flow, track obligations, and keep a simple monthly picture of the operation.",
      hotmart: "Buy on Hotmart",
      kiwify: "Buy on Kiwify",
      soon1t: "Landing page conversion checklist",
      soon1d: "A practical e-book for founders who need a page that explains the offer and asks for the sale.",
      soon2t: "Excel dashboard starter guide",
      soon2d: "An upcoming e-book on structuring trackers, KPIs, and monthly reports without spreadsheet chaos.",
      soon: "Coming soon",
      contactTitle: "Let’s build the next page, dashboard, or listing.",
      contactLead: "Send a brief, a spreadsheet, or a product link. I reply with scope, timeline, and the fastest path to delivery.",
      email: "Email",
      github: "GitHub",
      footerBlurb: "Freelance web development, spreadsheet automation, short-form video, and PT-BR localization.",
      rights: "Natan Peres de Oliveira. Portfolio hosted on GitHub Pages."
    },
    pt: {
      skip: "Ir para o conteúdo",
      navServices: "Serviços",
      navWork: "Projetos",
      navProducts: "Produtos",
      navContact: "Contato",
      hire: "Contratar",
      menu: "Abrir menu",
      eyebrow: "Disponível para projetos freelance",
      heroTitle: "Landing pages que convertem. Planilhas que trabalham sozinhas.",
      heroLead:
        "Sou Natan Peres de Oliveira — desenvolvedor web freelance, especialista em automação de Excel e Google Sheets, editor de vídeos curtos e especialista em localização de e-commerce para PT-BR. Entrego trabalho bilíngue para fundadores, operadores e vendedores de marketplace.",
      ctaFiverr: "Contratar no Fiverr",
      ctaFreelas: "Contratar no 99Freelas",
      heroNote: "Entrega em inglês e português do Brasil. Escopo claro, comunicação rápida e arquivos que você realmente usa.",
      cardTitle: "O que eu entrego",
      cardLead: "Quatro serviços objetivos, cada um com oferta ativa e demo funcional.",
      stack1: "Landing pages",
      stack1v: "Prontas para vender",
      stack2: "Excel / Sheets",
      stack2v: "Automatizado",
      stack3: "Vídeo curto",
      stack3v: "Com legendas",
      stack4: "Anúncios PT-BR",
      stack4v: "Localizados",
      stat1: "4",
      stat1l: "Serviços especializados",
      stat2: "3",
      stat2l: "Demos interativas ao vivo",
      stat3: "2",
      stat3l: "Idiomas de trabalho",
      stat4: "2",
      stat4l: "Marketplaces freelance",
      servicesTitle: "Serviços para vender, reportar e escalar",
      servicesLead: "Cada oferta mira um resultado de negócio, com caminho direto para contratar.",
      s1t: "Landing pages e sites de vendas",
      s1d: "Páginas responsivas com oferta clara, preço, prova e um caminho de conversão que funciona no celular.",
      s2t: "Automação de Excel e Sheets",
      s2d: "Dashboards, controles e pastas de KPI com fórmulas, filtros e layout que o time consegue manter.",
      s3t: "Edição de vídeos curtos",
      s3d: "Reels, TikToks e YouTube Shorts com ritmo, gancho e legendas dinâmicas que prendem a atenção.",
      s4t: "Localização de e-commerce PT-BR",
      s4d: "Anúncios de AliExpress, Alibaba e Amazon reescritos para busca, confiança e compra no Brasil.",
      gig: "Gig no Fiverr",
      freelas: "99Freelas",
      vinte: "VintePila",
      workTitle: "Projetos interativos em destaque",
      workLead: "Abra as demos ao vivo. Elas rodam no navegador, sem instalação e sem conta.",
      p1t: "Northstar Analytics",
      p1d: "Landing page SaaS completa com troca de preço, grade de recursos, depoimentos, FAQ e menu mobile.",
      p2t: "Dashboard financeiro de KPIs",
      p2d: "Filtre receita, despesas, lucro e margem por período, categoria e moeda. Edite linhas e exporte CSV.",
      p3t: "Gerador de relatório KPI em Excel",
      p3d: "Script Python documentado que monta uma pasta formatada com várias abas e fórmulas reais do Excel.",
      openDemo: "Abrir demo ao vivo",
      productsTitle: "Produtos digitais",
      productsLead: "Ferramentas práticas para operadores no Brasil, além de guias em preparação.",
      kitBadge: "Disponível agora",
      kitTitle: "Kit Controle Financeiro MEI",
      kitLead:
        "Kit de controle financeiro para MEI: organize o caixa, acompanhe obrigações e tenha uma visão mensal simples da operação.",
      hotmart: "Comprar na Hotmart",
      kiwify: "Comprar na Kiwify",
      soon1t: "Checklist de conversão para landing pages",
      soon1d: "E-book prático para fundadores que precisam de uma página que explica a oferta e pede a venda.",
      soon2t: "Guia inicial de dashboards em Excel",
      soon2d: "E-book em preparação sobre estrutura de controles, KPIs e relatórios mensais sem caos na planilha.",
      soon: "Em breve",
      contactTitle: "Vamos construir a próxima página, dashboard ou anúncio.",
      contactLead: "Envie um briefing, uma planilha ou o link do produto. Eu respondo com escopo, prazo e o caminho mais rápido de entrega.",
      email: "E-mail",
      github: "GitHub",
      footerBlurb: "Desenvolvimento web freelance, automação de planilhas, vídeo curto e localização PT-BR.",
      rights: "Natan Peres de Oliveira. Portfólio hospedado no GitHub Pages."
    }
  };

  const nav = document.getElementById("site-nav");
  const menuBtn = document.getElementById("menu-btn");
  const langButtons = document.querySelectorAll("[data-lang]");

  function applyLanguage(lang) {
    const dict = translations[lang] || translations.en;
    document.documentElement.lang = lang === "pt" ? "pt-BR" : "en";
    document.querySelectorAll("[data-i18n]").forEach(function (el) {
      const key = el.getAttribute("data-i18n");
      if (dict[key]) el.textContent = dict[key];
    });
    document.querySelectorAll("[data-i18n-aria]").forEach(function (el) {
      const key = el.getAttribute("data-i18n-aria");
      if (dict[key]) el.setAttribute("aria-label", dict[key]);
    });
    langButtons.forEach(function (btn) {
      btn.setAttribute("aria-pressed", btn.getAttribute("data-lang") === lang ? "true" : "false");
    });
    localStorage.setItem(STORAGE_KEY, lang);
  }

  function detectLanguage() {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved === "en" || saved === "pt") return saved;
    return (navigator.language || "").toLowerCase().startsWith("pt") ? "pt" : "en";
  }

  langButtons.forEach(function (btn) {
    btn.addEventListener("click", function () {
      applyLanguage(btn.getAttribute("data-lang"));
    });
  });

  if (menuBtn && nav) {
    menuBtn.addEventListener("click", function () {
      const open = nav.classList.toggle("open");
      menuBtn.setAttribute("aria-expanded", open ? "true" : "false");
    });
    nav.querySelectorAll("a").forEach(function (link) {
      link.addEventListener("click", function () {
        nav.classList.remove("open");
        menuBtn.setAttribute("aria-expanded", "false");
      });
    });
  }

  applyLanguage(detectLanguage());
})();
