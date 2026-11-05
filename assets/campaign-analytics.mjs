// Shared tracker for independently hosted PLF campaign sites.
// Install only with the dedicated PLF Campaign Sites measurement ID.
export const MAIN_PLF_MEASUREMENT_ID = 'G-7TCQS38CDH';
const CONSENT_KEY = 'plf-campaign-analytics-consent-v1';
const SLUG = /^[a-z0-9][a-z0-9._-]{0,99}$/;
const UTM_KEYS = ['utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'utm_id'];

export function cleanLocation(value) {
  const url = new URL(value);
  const clean = new URL(url.origin + url.pathname);
  for (const key of UTM_KEYS) {
    const value = url.searchParams.get(key);
    if (value && SLUG.test(value)) clean.searchParams.set(key, value);
  }
  return clean.href;
}

export function validateConfig(config) {
  if (!/^G-[A-Z0-9]+$/.test(config.measurementId || '') ||
      config.measurementId === MAIN_PLF_MEASUREMENT_ID ||
      /REPLACE|EXAMPLE|PENDING/.test(config.measurementId)) {
    throw new Error('Use the separate PLF Campaign Sites measurement ID. The main PLF ID is blocked.');
  }
  for (const key of ['siteId', 'campaignId', 'formId']) {
    if (!SLUG.test(config[key] || '')) throw new Error(`Invalid ${key}: use a static, lowercase slug.`);
  }
  if (!['microsoft-embed', 'owned'].includes(config.formMode)) throw new Error('Set formMode explicitly.');
  return Object.freeze({ ...config });
}

export function createTracker(input, env = window) {
  const config = validateConfig(input);
  const doc = env.document;
  let consent = 'unknown';
  try { consent = env.localStorage.getItem(CONSENT_KEY) || 'unknown'; } catch {}
  let loaded = false;
  let pageSent = false;
  let formSent = false;
  let formVisible = false;
  let submissionSent = false;
  const ga = (...args) => {
    env.dataLayer = env.dataLayer || [];
    env.dataLayer.push((function () { return arguments; })(...args));
  };
  const allowedHost = () => (config.allowedHosts || []).includes(env.location.hostname);
  const params = () => ({
    send_to: config.measurementId,
    site_id: config.siteId,
    campaign_id: config.campaignId,
    form_id: config.formId,
    page_location: cleanLocation(env.location.href),
    page_title: config.pageTitle || config.siteId,
    page_referrer: (() => {
      try { const r = new URL(doc.referrer); return r.origin + r.pathname; } catch { return ''; }
    })()
  });
  const emit = name => {
    if (consent !== 'granted' || !loaded || !allowedHost()) return false;
    ga('event', name, params());
    return true;
  };
  const flushViews = () => {
    if (!pageSent) pageSent = emit('page_view');
    if (formVisible && !formSent) formSent = emit('form_view');
  };
  const start = () => {
    if (!allowedHost() || consent !== 'granted') return;
    env['ga-disable-' + config.measurementId] = false;
    if (!loaded) {
      if (doc.querySelector('script[src*="googletagmanager.com/"]')) {
        throw new Error('A Google tag already exists. Review the site before adding a second tracker.');
      }
      ga('consent', 'default', {
        analytics_storage: 'granted', ad_storage: 'denied',
        ad_user_data: 'denied', ad_personalization: 'denied'
      });
      ga('js', new Date());
      ga('config', config.measurementId, {
        send_page_view: false,
        allow_google_signals: false,
        allow_ad_personalization_signals: false,
        page_location: cleanLocation(env.location.href),
        page_title: config.pageTitle || config.siteId,
        page_referrer: params().page_referrer
      });
      const script = doc.createElement('script');
      script.async = true;
      script.src = 'https://www.googletagmanager.com/gtag/js?id=' + config.measurementId;
      doc.head.appendChild(script);
      loaded = true;
    } else {
      ga('consent', 'update', { analytics_storage: 'granted' });
    }
    flushViews();
  };
  const tracker = {
    config,
    get consent() { return consent; },
    setConsent(granted) {
      consent = granted ? 'granted' : 'denied';
      try { env.localStorage.setItem(CONSENT_KEY, consent); } catch {}
      if (granted) start();
      else {
        env['ga-disable-' + config.measurementId] = true;
        if (loaded) ga('consent', 'update', { analytics_storage: 'denied' });
      }
    },
    recordFormView() { formVisible = true; flushViews(); },
    recordFormLinkClick() { return emit('form_link_click'); },
    recordCtaClick() { return emit('cta_click'); },
    recordConfirmedSubmission() {
      // Only first-party forms with a confirmed backend response may call this.
      if (config.formMode !== 'owned' || submissionSent) return false;
      submissionSent = emit('generate_lead');
      return submissionSent;
    }
  };
  start();
  return tracker;
}

export function mountCampaignAnalytics(config) {
  const tracker = createTracker(config);
  const style = document.createElement('style');
  style.textContent = `.plf-analytics-banner{position:fixed;z-index:1000;bottom:16px;left:16px;right:16px;max-width:680px;background:#202b29;color:#fdf8f0;padding:20px;box-shadow:0 4px 24px #0003;font:14px/1.5 'Work Sans',Arial,sans-serif}.plf-analytics-banner p{margin:0 0 14px}.plf-analytics-banner button{border:1px solid #fdf8f0;background:#fdf8f0;color:#202b29;font:inherit;padding:9px 14px;margin-right:10px;cursor:pointer}.plf-analytics-banner button[data-decline]{background:transparent;color:#fdf8f0}.plf-analytics-banner a{color:inherit}.plf-analytics-preferences{font:inherit;border:0;background:none;padding:0;color:inherit;text-decoration:underline;text-underline-offset:4px;cursor:pointer}.plf-analytics-banner button:focus-visible,.plf-analytics-preferences:focus-visible{outline:3px solid #e64324;outline-offset:3px}`;
  document.head.appendChild(style);
  function showPreferences() {
    const old = document.querySelector('.plf-analytics-banner');
    if (old) return;
    const banner = document.createElement('section');
    banner.className = 'plf-analytics-banner';
    banner.setAttribute('aria-label', 'Optional usage analytics');
    banner.innerHTML = '<p>Allow optional usage analytics? Google Analytics helps PLF understand which campaigns bring visitors. Form answers are not sent to Google Analytics. <a href="https://pacificlegal.org/privacy-policy/" target="_blank" rel="noopener">Privacy policy</a></p><button type="button" data-allow>Allow analytics</button><button type="button" data-decline>Decline</button>';
    const finish = granted => { tracker.setConsent(granted); banner.remove(); };
    banner.querySelector('[data-allow]').addEventListener('click', () => finish(true));
    banner.querySelector('[data-decline]').addEventListener('click', () => finish(false));
    document.body.appendChild(banner);
  }
  if (tracker.consent === 'unknown') showPreferences();
  document.querySelectorAll('[data-analytics-preferences]').forEach(button => button.addEventListener('click', showPreferences));
  document.querySelectorAll('[data-track-form-link]').forEach(link => link.addEventListener('click', () => tracker.recordFormLinkClick()));
  document.querySelectorAll('[data-track-cta]').forEach(link => link.addEventListener('click', () => tracker.recordCtaClick()));
  const panel = document.querySelector('[data-track-form-view]');
  if (panel && 'IntersectionObserver' in window) {
    const observer = new IntersectionObserver(entries => {
      if (entries.some(entry => entry.isIntersecting)) { tracker.recordFormView(); observer.disconnect(); }
    }, { threshold: 0.15 });
    observer.observe(panel);
  }
  return tracker;
}
