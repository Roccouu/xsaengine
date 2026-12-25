/* ==========================================================================
   XSAEngine v1.0.0 — Reactive Component Application
   Architecture: Built with Rocfor.js (R.Component & R.r Utilities)
   Author: Roberto Carlos Romay Medina (Roccou)
   ========================================================================== */
(function (w, d) {
  'use strict';

  var Roc = w.R || w.Rocfor || w.Rocforjs;
  if (!Roc || !Roc.Component) {
    console.error('XSAEngine Web Error: Rocfor.js v1.0.0 could not be initialized.');
    return;
  }

  /* ------------------------------------------------------------------------
     Application State Store
     ------------------------------------------------------------------------ */
  var AppStore = {
    lang: d.documentElement.getAttribute('lang') === 'es' ? 'es' : 'en',
    theme: d.documentElement.getAttribute('data-theme') === 'light' ? 'light' : 'dark',
    activeModeTab: 'free',
    apiFilter: '',
    instances: {},

    t: function () {
      return w.XSA_I18N[this.lang] || w.XSA_I18N.en;
    },

    setLang: function (newLang) {
      if (newLang !== 'en' && newLang !== 'es') return;
      this.lang = newLang;
      d.documentElement.setAttribute('lang', newLang);
      try { localStorage.setItem('xsa-lang', newLang); } catch (e) {}
      this.renderAll();
    },

    toggleTheme: function () {
      this.theme = this.theme === 'dark' ? 'light' : 'dark';
      d.documentElement.setAttribute('data-theme', this.theme);
      try { localStorage.setItem('xsa-theme', this.theme); } catch (e) {}
      if (this.instances.navbar) {
        this.instances.navbar.mount();
      }
    },

    renderAll: function () {
      var self = this;
      Object.keys(this.instances).forEach(function (key) {
        if (self.instances[key] && typeof self.instances[key].mount === 'function') {
          self.instances[key].mount();
        }
      });
    }
  };

  /* ------------------------------------------------------------------------
     Component 1: Sticky Navbar
     ------------------------------------------------------------------------ */
  class XSANavbarComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().nav;
      var themeLabel = AppStore.theme === 'dark' ? '☀ ' + txt.themeLight : '☾ ' + txt.themeDark;
      var langLabel = AppStore.lang === 'en' ? 'ES' : 'EN';

      this.ui = this.Component(`
header.xsa-navbar
	.xsa-container.xsa-navbar-inner
		a.xsa-brand(href="#")
			span XSAEngine
			span.xsa-brand-badge v1.0.0
		ul#xsa-nav-list.xsa-nav-links
		.xsa-nav-controls
			button#xsa-btn-lang.xsa-ctrl-btn(type="button", title="Switch Language") ${langLabel}
			button#xsa-btn-theme.xsa-ctrl-btn(type="button", title="Toggle Theme") ${themeLabel}
			a#xsa-nav-download.xsa-nav-cta(href="#") ${txt.downloadBtn}
`);

      this.ui.render(this.props.container);

      var navList = this.ui.getChild('xsa-nav-list');
      var links = [
        { href: '#xsa-modes-mount', label: txt.modes },
        { href: '#xsa-arch-mount', label: txt.arch },
        { href: '#xsa-sql-mount', label: txt.sql },
        { href: '#xsa-crypto-mount', label: txt.crypto },
        { href: '#xsa-api-mount', label: txt.api }
      ];

      if (navList) {
        this.r.map(links, function (item) {
          var liBlock = self.Block(`
li
	a(href="${item.href}") ${item.label}
`);
          liBlock.setBlock(navList);
        });
      }

      var btnLang = this.ui.getChild('xsa-btn-lang');
      var btnTheme = this.ui.getChild('xsa-btn-theme');

      if (btnLang) {
        btnLang.addEventListener('click', function () {
          AppStore.setLang(AppStore.lang === 'en' ? 'es' : 'en');
        });
      }
      if (btnTheme) {
        btnTheme.addEventListener('click', function () {
          AppStore.toggleTheme();
        });
      }
    }
  }

  /* ------------------------------------------------------------------------
     Component 2: Hero Section & Key Architecture Metrics
     ------------------------------------------------------------------------ */
  class XSAHeroComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().hero;

      this.ui = this.Component(`
.xsa-hero
	.xsa-container.xsa-hero-grid
		.xsa-pill ${txt.pill}
		h1.xsa-hero-title ${txt.title}
		p.xsa-hero-subtitle ${txt.subtitle}
		.xsa-hero-actions
			a#xsa-hero-download.xsa-btn-primary(href="#") ${txt.ctaBook}
			a.xsa-btn-secondary(href="#xsa-modes-mount") ${txt.ctaCode}
		#xsa-metrics-target.xsa-metrics-grid
`);

      this.ui.render(this.props.container);

      var metricsGrid = this.ui.getChild('xsa-metrics-target');

      if (metricsGrid) {
        this.r.map(txt.metrics, function (m) {
          var mBlock = self.Block(`
.xsa-metric-card
	.xsa-metric-value ${m.value}
	.xsa-metric-label ${m.label}
`);
          mBlock.setBlock(metricsGrid);
        });
      }
    }
  }

  /* ------------------------------------------------------------------------
     Component 3: Interactive Dual-Mode Code Workbench (Free Mode vs DBMS Mode)
     ------------------------------------------------------------------------ */
  class XSAModesComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().modes;
      var isFree = AppStore.activeModeTab === 'free';

      var freeClass = isFree ? 'xsa-tab-btn active' : 'xsa-tab-btn';
      var dbmsClass = !isFree ? 'xsa-tab-btn active' : 'xsa-tab-btn';
      var activeMeta = isFree ? txt.freeMeta : txt.dbmsMeta;
      var activeCaption = isFree ? txt.freeCaption : txt.dbmsCaption;
      var activeCode = isFree ? txt.freeCode : txt.dbmsCode;

      this.ui = this.Component(`
.xsa-section.xsa-section-alt
	.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		.xsa-tabs-bar
			button#xsa-tab-free(type="button", class="${freeClass}") ${txt.tabFree}
			button#xsa-tab-dbms(type="button", class="${dbmsClass}") ${txt.tabDbms}
		.xsa-code-window
			.xsa-code-header
				.xsa-code-meta
					.xsa-dots
						span.xsa-dot.xsa-dot-red
						span.xsa-dot.xsa-dot-yellow
						span.xsa-dot.xsa-dot-green
					span ${activeMeta}
				button#xsa-btn-copy.xsa-copy-btn(type="button") ${txt.copyBtn}
			pre#xsa-code-target.xsa-code-body
			.xsa-mode-caption ${activeCaption}
`);

      this.ui.render(this.props.container);

      var codeEl = this.ui.getChild('xsa-code-target');
      if (codeEl) {
        codeEl.textContent = activeCode;
      }

      var tabFree = this.ui.getChild('xsa-tab-free');
      var tabDbms = this.ui.getChild('xsa-tab-dbms');
      var btnCopy = this.ui.getChild('xsa-btn-copy');

      if (tabFree) {
        tabFree.addEventListener('click', function () {
          AppStore.activeModeTab = 'free';
          self.mount();
        });
      }
      if (tabDbms) {
        tabDbms.addEventListener('click', function () {
          AppStore.activeModeTab = 'dbms';
          self.mount();
        });
      }
      if (btnCopy) {
        btnCopy.addEventListener('click', function () {
          if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(activeCode);
            btnCopy.textContent = txt.copiedBtn;
            setTimeout(function () {
              btnCopy.textContent = txt.copyBtn;
            }, 1600);
          }
        });
      }
    }
  }

  /* ------------------------------------------------------------------------
     Component 4: Frost Atomic Architecture & Vector SVG Diagrams
     ------------------------------------------------------------------------ */
/*   class XSAArchComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().arch;

      this.ui = this.Component(`
.xsa-section
	#xsa-arch-container.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		#xsa-arch-target.xsa-arch-grid
`);

      this.ui.render(this.props.container);

      var archGrid = this.ui.getChild('xsa-arch-target');
      if (archGrid) {
        this.r.map(txt.cards, function (c) {
          var cardBlock = self.Block(`
.xsa-card
	.xsa-card-top
		span.xsa-card-file ${c.file}
		span.xsa-tag-pill ${c.badge}
	h3.xsa-card-title ${c.title}
	p.xsa-card-desc ${c.desc}
`);
          cardBlock.setBlock(archGrid);
        });
      }

      var archContainer = this.ui.getChild('xsa-arch-container');
      var diagrams = [
        { id: 'xsa-img-arch', file: 'xsa-architecture.svg', label: txt.diag1Label },
        { id: 'xsa-img-dbms', file: 'xsa-dbms-schema.svg', label: txt.diag2Label }
      ];

      if (archContainer) {
        this.r.map(diagrams, function (diag) {
          var diagBlock = self.Block(`
.xsa-diagram-frame
	img#${diag.id}
	p.xsa-diagram-label ${diag.label}
`);
          diagBlock.setBlock(archContainer);
          var imgEl = self.r.$(diag.id);
          if (imgEl) {
            imgEl.alt = diag.label;
            imgEl.onerror = function () {
              if (this.getAttribute('data-fallback') !== '1') {
                this.setAttribute('data-fallback', '1');
                this.src = './assets/diagrams/' + diag.file;
              }
            };
            imgEl.src = './assets/diagrams/' + diag.file;
          }
        });
      }
    }
  } */

  /* ------------------------------------------------------------------------
     Component 4: Frost Atomic Architecture & Vector SVG Diagrams
     ------------------------------------------------------------------------ */
/*   class XSAArchComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().arch;

      this.ui = this.Component(`
.xsa-section
	#xsa-arch-container.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		#xsa-arch-target.xsa-arch-grid
`);

      this.ui.render(this.props.container);

      var archGrid = this.ui.getChild('xsa-arch-target');
      if (archGrid) {
        this.r.map(txt.cards, function (c) {
          var cardBlock = self.Block(`
.xsa-card
	.xsa-card-top
		span.xsa-card-file ${c.file}
		span.xsa-tag-pill ${c.badge}
	h3.xsa-card-title ${c.title}
	p.xsa-card-desc ${c.desc}
`);
          cardBlock.setBlock(archGrid);
        });
      }

      var archContainer = this.ui.getChild('xsa-arch-container');
      var diagrams = [
        { id: 'xsa-obj-arch', file: 'xsa-architecture.svg', label: txt.diag1Label },
        { id: 'xsa-obj-dbms', file: 'xsa-dbms-schema.svg', label: txt.diag2Label }
      ];

      if (archContainer) {
        this.r.map(diagrams, function (diag) {
          var frameBlock = self.Block(`
.xsa-diagram-frame
	#${diag.id}.xsa-svg-slot
	p.xsa-diagram-label ${diag.label}
`);
          frameBlock.setBlock(archContainer);

          var slotEl = self.r.$(diag.id);
          if (slotEl) {
            var objEl = d.createElement('object');
            objEl.type = 'image/svg+xml';
            objEl.data = './assets/diagrams/' + diag.file;
            objEl.style.width = '100%';
            objEl.style.height = 'auto';
            objEl.style.display = 'block';
            objEl.setAttribute('aria-label', diag.label);
            self.r.elementInsertChild(slotEl, objEl);
          }
        });
      }
    }
  } */

  /* ------------------------------------------------------------------------
     Component 4: Frost Atomic Architecture & Vector SVG Diagrams
     ------------------------------------------------------------------------ */
  class XSAArchComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().arch;

      this.ui = this.Component(`
        .xsa-section
          #xsa-arch-container.xsa-container
            .xsa-section-header
              .xsa-section-kicker ${txt.kicker}
              h2.xsa-section-title ${txt.title}
              p.xsa-section-desc ${txt.desc}
            #xsa-arch-target.xsa-arch-grid
        `);

      this.ui.render(this.props.container);

      var archGrid = this.ui.getChild('xsa-arch-target');
      if (archGrid) {
        this.r.map(txt.cards, function (c) {
          var cardBlock = self.Block(`
            .xsa-card
              .xsa-card-top
                span.xsa-card-file ${c.file}
                span.xsa-tag-pill ${c.badge}
              h3.xsa-card-title ${c.title}
              p.xsa-card-desc ${c.desc}
            `);
          cardBlock.setBlock(archGrid);
        });
      }

      var archContainer = this.ui.getChild('xsa-arch-container');
      var diagrams = [
        { id: 'xsa-obj-arch', file: 'xsa-architecture.svg', label: txt.diag1Label },
        { id: 'xsa-obj-dbms', file: 'xsa-dbms-schema.svg', label: txt.diag2Label }
      ];

      if (archContainer) {
        this.r.map(diagrams, function (diag) {
          var frameBlock = self.Block(`
            .xsa-diagram-frame
              #${diag.id}.xsa-svg-slot
              p.xsa-diagram-label ${diag.label}
            `);
          frameBlock.setBlock(archContainer);

          var slotEl = self.r.$(diag.id);
          if (slotEl) {
            fetch('./assets/diagrams/' + diag.file)
              .then(function (res) { return res.text(); })
              .then(function (svgText) {
                var cleanSvg = svgText
                  .replace(/<\?xml[\s\S]*?\?>/gi, '')
                  .replace(/<script[\s\S]*?<\/script>/gi, '')
                  .trim();
                if (cleanSvg.indexOf('xmlns=') === -1) {
                  cleanSvg = cleanSvg.replace('<svg', '<svg xmlns="http://w3.org"');
                }
                slotEl.innerHTML = cleanSvg;
              })
              .catch(function (err) {
                console.warn('SVG load warning:', err);
              });
          }
        });
      }
    }
  }


  
  /* ------------------------------------------------------------------------
     Component 5: SQL Grammar Matrix & Native Pre-Lexer Directives
     ------------------------------------------------------------------------ */
  class XSASqlComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().sql;

      this.ui = this.Component(`
.xsa-section.xsa-section-alt
	.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		#xsa-sql-target.xsa-sql-grid
`);

      this.ui.render(this.props.container);

      var sqlGrid = this.ui.getChild('xsa-sql-target');
      if (sqlGrid) {
        this.r.map(txt.categories, function (cat) {
          var catBlock = self.Block(`
.xsa-sql-card
	h3 ${cat.title}
	.xsa-sql-tokens
`);
          catBlock.setBlock(sqlGrid);
          var tokensWrap = catBlock.getChild(1);
          if (tokensWrap) {
            self.r.map(cat.tokens, function (tok) {
              var tokBlock = self.Block(`span.xsa-token ${tok}`);
              tokBlock.setBlock(tokensWrap);
            });
          }
        });
      }
    }
  }

  /* ------------------------------------------------------------------------
     Component 6: Dual Native SQL Cryptography (CHRTRAN & ENCDEC)
     ------------------------------------------------------------------------ */
  class XSACryptoComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var txt = AppStore.t().crypto;

      this.ui = this.Component(`
.xsa-section
	.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		#xsa-crypto-target.xsa-crypto-grid
`);

      this.ui.render(this.props.container);

      var cryptoGrid = this.ui.getChild('xsa-crypto-target');
      if (cryptoGrid) {
        var chrCard = this.Block(`
.xsa-crypto-card
	span.xsa-crypto-badge.xsa-crypto-purple ${txt.chrtranBadge}
	h3.xsa-card-title ${txt.chrtranTitle}
	code#xsa-syn-chrtran.xsa-crypto-syntax
	p.xsa-card-desc ${txt.chrtranDesc}
`);
        chrCard.setBlock(cryptoGrid);

        var encCard = this.Block(`
.xsa-crypto-card
	span.xsa-crypto-badge.xsa-crypto-amber ${txt.encdecBadge}
	h3.xsa-card-title ${txt.encdecTitle}
	code#xsa-syn-encdec.xsa-crypto-syntax
	p.xsa-card-desc ${txt.encdecDesc}
`);
        encCard.setBlock(cryptoGrid);

        var synChr = chrCard.getChild('xsa-syn-chrtran');
        var synEnc = encCard.getChild('xsa-syn-encdec');
        if (synChr) synChr.textContent = txt.chrtranSyntax;
        if (synEnc) synEnc.textContent = txt.encdecSyntax;
      }
    }
  }

  /* ------------------------------------------------------------------------
     Component 7: Live API Explorer with Instant Filtering
     ------------------------------------------------------------------------ */
  class XSAApiComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    renderList() {
      var txt = AppStore.t().api;
      var listEl = this.ui.getChild('xsa-api-results');
      if (!listEl) return;

      var q = AppStore.apiFilter.toLowerCase().trim();
      var filtered = this.r.filter(txt.items, function (item) {
        return !q || item.sig.toLowerCase().indexOf(q) !== -1 || item.desc.toLowerCase().indexOf(q) !== -1;
      });

      listEl.innerHTML = '';
      if (!filtered.length) {
        var emptyBlock = this.Block(`p.xsa-card-desc ${txt.emptyMsg}`);
        emptyBlock.setBlock(listEl);
        return;
      }

      var self = this;
      this.r.map(filtered, function (item) {
        var cardBlock = self.Block(`
.xsa-api-item
	.xsa-api-sig
	.xsa-api-desc ${item.desc}
`);
        cardBlock.setBlock(listEl);
        var sigEl = cardBlock.getChild(0);
        if (sigEl) sigEl.textContent = item.sig;
      });
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().api;

      this.ui = this.Component(`
.xsa-section.xsa-section-alt
	.xsa-container
		.xsa-section-header
			.xsa-section-kicker ${txt.kicker}
			h2.xsa-section-title ${txt.title}
			p.xsa-section-desc ${txt.desc}
		.xsa-api-search-wrap
			input#xsa-api-search.xsa-api-input(type="text", placeholder="${txt.placeholder}")
		#xsa-api-results.xsa-api-list
`);

      this.ui.render(this.props.container);

      var searchInput = this.ui.getChild('xsa-api-search');
      if (searchInput) {
        searchInput.value = AppStore.apiFilter;
        searchInput.addEventListener('input', function (e) {
          AppStore.apiFilter = e.target.value;
          self.renderList();
        });
      }

      this.renderList();
    }
  }

  /* ------------------------------------------------------------------------
     Component 8: Official Documentation Book CTA (href="#")
     ------------------------------------------------------------------------ */
  class XSABookComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var txt = AppStore.t().book;

      this.ui = this.Component(`
.xsa-section
	.xsa-container
		.xsa-book-box
			.xsa-book-info
				.xsa-section-kicker ${txt.kicker}
				h2.xsa-book-title ${txt.title}
				p.xsa-book-desc ${txt.desc}
			a#xsa-book-download.xsa-btn-primary(href="https://roccouu.github.io/xsaengine/docs/project-book/xsaengine-v100-book-en.pdf") ${txt.cta}
`);

      this.ui.render(this.props.container);
    }
  }

  /* ------------------------------------------------------------------------
     Component 9: Footer
     ------------------------------------------------------------------------ */
  class XSAFooterComponent extends Roc.Component {
    constructor(props) {
      super(props);
      this.ui = null;
    }

    mount() {
      if (this.ui) this.ui.delComponent();
      var self = this;
      var txt = AppStore.t().footer;

      this.ui = this.Component(`
footer.xsa-footer
	.xsa-container.xsa-footer-inner
		.xsa-footer-copy
			p ${txt.copy}
			p ${txt.powered}
		#xsa-footer-links.xsa-footer-links
`);

      this.ui.render(this.props.container);

      var linksWrap = this.ui.getChild('xsa-footer-links');
      if (linksWrap) {
        var fLinks = [
          { href: 'https://github.com/Roccouu/xsaengine', label: txt.githubRepo, target: '_blank' },
          { href: 'https://github.com/Roccouu/rocfor', label: txt.rocforRepo, target: '_blank' },
          { href: '../README.md', label: txt.readmeEn, target: '_blank' },
          { href: '../README.es.md', label: txt.readmeEs, target: '_blank' }
        ];
        this.r.map(fLinks, function (fl) {
          var aBlock = self.Block(`a(href="${fl.href}", target="${fl.target}") ${fl.label}`);
          aBlock.setBlock(linksWrap);
        });
      }
    }
  }

  /* ------------------------------------------------------------------------
     Bootstrap Application on DOMContentLoaded
     ------------------------------------------------------------------------ */
  d.addEventListener('DOMContentLoaded', function () {
    AppStore.instances = {
      navbar: new XSANavbarComponent({ container: 'xsa-navbar-mount' }),
      hero: new XSAHeroComponent({ container: 'xsa-hero-mount' }),
      modes: new XSAModesComponent({ container: 'xsa-modes-mount' }),
      arch: new XSAArchComponent({ container: 'xsa-arch-mount' }),
      sql: new XSASqlComponent({ container: 'xsa-sql-mount' }),
      crypto: new XSACryptoComponent({ container: 'xsa-crypto-mount' }),
      api: new XSAApiComponent({ container: 'xsa-api-mount' }),
      book: new XSABookComponent({ container: 'xsa-book-mount' }),
      footer: new XSAFooterComponent({ container: 'xsa-footer-mount' })
    };

    AppStore.renderAll();
  });
})(window, document);
