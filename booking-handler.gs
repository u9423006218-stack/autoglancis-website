/**
 * =====================================================
 * AUTOGLANCIS - Google Calendar Booking Handler
 * =====================================================
 * 
 * This Google Apps Script receives booking requests from
 * your static booking-modal.html and creates real events
 * in your Google Calendar (with conflict detection + real availability).
 *
 * SETUP INSTRUCTIONS (read carefully):
 *
 * 1. Go to https://script.google.com and create a NEW PROJECT
 * 2. Delete the default myFunction code
 * 3. Paste this entire file content
 * 4. Click Save (give it a name like "AutoGlancis Booking")
 * 5. Click "Deploy" → "New deployment"
 *    - Type: Web app
 *    - Description: AutoGlancis public booking form
 *    - Execute as: Me
 *    - Who has access: Anyone (or "Anyone, even anonymous")
 * 6. Click "Deploy" and AUTHORIZE when prompted (important!)
 * 7. Copy the "Web app URL" (it ends with /exec)
 * 8. Open booking-modal.html and replace the placeholder URL
 *    with your real URL (look for BOOKING_SCRIPT_URL)
 * 9. Deploy your website (git push) and test
 *
 * AFTER PASTING THE CODE (CRITICAL FOR NEW FUNCTIONS):
 * - After step 3 (paste), you **MUST** click the Save icon (floppy disk) at the top of the editor.
 * - Then reload the entire page (F5 / Ctrl+R).
 * - Only then will all functions (including the new cancellation ones) appear in the "Select function" dropdown next to the Run ▶ button.
 * - If a function is still missing after save+reload, there is likely a red syntax error at the bottom of the editor - fix it and save again.
 *
 * IMPORTANT NOTES:
 * - The first time someone books it may take 5-10 seconds
 * - All times are handled in Europe/Riga timezone
 * - If you change your Google Calendar settings, re-deploy the script
 *
 * CANCELLATIONS:
 * - Bookings do NOT include any email cancellation links/buttons.
 * - Cancellations and rescheduling are handled exclusively via WhatsApp (+371 2568 9885) or phone call.
 * - Automatic Calendar deletion / cancellation emails are disabled.
 *
 * Created for autoglancis.lv - Mobile car detailing (Ventspils)
 *
 * Hosted Stripe Checkout flow (server creates session with correct unit_amount in cents).
 * Return handling + extension noise suppression improved on client.
 */

// =====================================================
// CONFIGURATION
// =====================================================

/**
 * Removes any legacy cancellation detector triggers if they were previously installed.
 */
function removeCancellationDetectorTriggers() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'checkForCancelledBookings') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  try {
    PropertiesService.getScriptProperties().deleteProperty('KNOWN_BOOKINGS');
  } catch (e) {}
  console.log('All legacy cancellation detector triggers removed.');
}

function setupCancellationDetector() {
  removeCancellationDetectorTriggers();
}

const CONFIG = {
  BUSINESS_NAME: 'AutoGlancis',
  BUSINESS_EMAIL: 'autoglancis@gmail.com',
  CALENDAR: CalendarApp.getDefaultCalendar(),
  EVENT_COLOR: 7,
  TIMEZONE: 'Europe/Riga',
  BUFFER_MINUTES: 30
};

const SERVICE_DURATIONS = {
  'standarta-salona-atra-tirisana': 2.5,
  'auto-salona-tirisana-60': 4,
  'detalizeta-kimiska-apstrade-120': 8,
  'standarta-auto-arpuses-tirisana': 1,
  'auto-arpuses-detalizeta-tirisana-45': 2.5,
  'majaslapu-izstrade-uznemumiem': 1,
  'virs-uz-stundu': 2
};

// Required notice period (in hours) before the service start time.
// Unified to a minimum of 12 hours for ALL services (owner needs preparation time).
const NOTICE_HOURS = {
  // All services now default to 12h. No shorter-notice exceptions.
};

// STRIPE CONFIG - DO NOT commit real secret keys to git or leave in deployed source!
// Best practice: run setupStripeSecretKey() in the editor (after temp-pasting the key), 
// then immediately replace key with placeholder in BOTH places below, Save, and Redeploy Web App.
// The code falls back to PropertiesService + this placeholder only as last resort.
// IMPORTANT: Never commit real secret keys. Use the setup function below (run in editor), then DELETE the key value from this source file + from setup func, then redeploy Web App.
const STRIPE_SECRET_KEY_FALLBACK = 'YOUR_STRIPE_SECRET_KEY_HERE'; // placeholder - real key belongs ONLY in Script Properties (via setupStripeSecretKey) or temporarily here for one-time setup only.

// =====================================================
// MAIN ENTRY POINTS
// =====================================================

function doPost(e) {
  var headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };

  try {
    var params = JSON.parse(e.postData.contents || "{}");

    if (params.action === 'createStripeCheckoutSession') {
      // Stripe Checkout (hosted) - creates session server-side for security
      let stripeSecret = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
      if (!stripeSecret) {
        stripeSecret = STRIPE_SECRET_KEY_FALLBACK;
      }
      if (!stripeSecret || stripeSecret.indexOf('YOUR_') === 0 || !stripeSecret.startsWith('sk_')) {
        return createJsonOutputWithHeaders({ 
          success: false, 
          error: 'Stripe nav konfigurēts pareizi (nepareiza atslēga). Lūdzu: 1) Atveriet Apps Script projektu. 2) Izpildiet setupStripeSecretKey() (pagaidām ielīmējiet reālo sk_live_... atslēgu iekšā, izpildiet, tad atgrieziet placeholder). 3) Pārbaudiet Project settings > Script properties. 4) Save + Redeploy Web App. Pēc tam atjauniniet BOOKING_SCRIPT_URL HTML failā ja URL mainījās.' 
        }, headers);
      }

      console.log('Stripe secret loaded (prefix: ' + stripeSecret.substring(0,8) + '..., source: ' + (PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY') ? 'PropertiesService' : 'FALLBACK') + ')');

      // Robust amountCents: always integer cents, never float/NaN/string with comma etc.
      let amountCents = Math.round( parseFloat( String( params.amountCents || 0 ) ) );
      if (isNaN(amountCents)) amountCents = 0;
      console.log('createStripeCheckoutSession: received amountCents=' + amountCents + ' (raw=' + params.amountCents + ') for ' + (params.serviceKey || params.serviceName));
      console.log('Stripe form integers being sent: unit_amount=' + Math.round(amountCents) + ', quantity=1 (as string)');
      if (!amountCents || amountCents < 50) {
        return createJsonOutputWithHeaders({ success: false, error: 'Nederīga summa maksājumam (' + amountCents + ' centi). Minimālā ~0,50 €.' }, headers);
      }

      const serviceName = params.serviceName || 'Pakalpojums';
      const description = `Datums: ${params.date} ${params.time} • ${params.name} • ${params.location}`;

      // Build metadata for later verification/booking creation
      const metadata = {
        serviceKey: params.serviceKey || '',
        date: params.date || '',
        time: params.time || '',
        name: params.name || '',
        phone: params.phone || '',
        email: params.email || '',
        location: params.location || '',
        notes: (params.notes || '').substring(0, 400),
        durationHours: params.durationHours || '',
        m2: params.m2 || ''
      };

      // success/cancel can be passed from client or default
      const origin = params.origin || 'https://localhost:8000'; // client can send window.location.origin
      const successUrl = params.successUrl || (origin + '/booking-modal.html?stripe_success=1&session_id={CHECKOUT_SESSION_ID}');
      const cancelUrl = params.cancelUrl || (origin + '/booking-modal.html?stripe_canceled=1');

      const payload = {
        'payment_method_types[]': 'card',
        'line_items[0][price_data][currency]': 'eur',
        'line_items[0][price_data][product_data][name]': serviceName,
        'line_items[0][price_data][product_data][description]': description,
        'line_items[0][price_data][unit_amount]': String( Math.round(amountCents) ),
        'line_items[0][quantity]': '1',
        mode: 'payment',
        success_url: successUrl,
        cancel_url: cancelUrl,
        'metadata[serviceKey]': metadata.serviceKey,
        'metadata[serviceName]': serviceName,
        'metadata[date]': metadata.date,
        'metadata[time]': metadata.time,
        'metadata[name]': metadata.name,
        'metadata[phone]': metadata.phone,
        'metadata[email]': metadata.email,
        'metadata[location]': metadata.location,
        'metadata[notes]': metadata.notes,
        'metadata[durationHours]': metadata.durationHours,
        'metadata[m2]': metadata.m2,
        customer_email: params.email || ''
      };

      try {
        const sessionResponse = UrlFetchApp.fetch('https://api.stripe.com/v1/checkout/sessions', {
          method: 'post',
          headers: {
            Authorization: 'Bearer ' + stripeSecret,
            'Content-Type': 'application/x-www-form-urlencoded'
          },
          payload: payload,
          muteHttpExceptions: true   // CRITICAL: prevents "Exception ... (use muteHttpExceptions)" and gives full error body for 4xx/5xx
        });

        const responseCode = sessionResponse.getResponseCode();
        const responseText = sessionResponse.getContentText();
        let session;
        try {
          session = JSON.parse(responseText);
        } catch (p) {
          session = {};
        }

        if (responseCode >= 200 && responseCode < 300 && session.id && session.url) {
          return createJsonOutputWithHeaders({ 
            success: true, 
            url: session.url, 
            sessionId: session.id 
          }, headers);
        } else {
          const stripeErr = (session && session.error && session.error.message) ? session.error.message : (responseText || 'HTTP ' + responseCode);
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: 'Stripe API kļūda: ' + stripeErr + ' (HTTP ' + responseCode + ', amountCents used: ' + amountCents + ')'
          }, headers);
        }
      } catch (e) {
        return createJsonOutputWithHeaders({ 
          success: false, 
          error: 'Stripe API kļūda: ' + e.toString() + ' (amountCents: ' + amountCents + ')'
        }, headers);
      }
    }

    if (params.action === 'verifyStripeAndCreateBooking') {
      // Called from client after redirect back from Stripe Checkout success
      let stripeSecret = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
      if (!stripeSecret) {
        stripeSecret = STRIPE_SECRET_KEY_FALLBACK;
      }
      if (!stripeSecret || stripeSecret.indexOf('YOUR_') === 0 || !stripeSecret.startsWith('sk_')) {
        return createJsonOutputWithHeaders({ 
          success: false, 
          error: 'Stripe nav konfigurēts pareizi (nepareiza atslēga). Lūdzu izpildiet setupStripeSecretKey() Apps Script editorā (pagaidām ielīmējiet reālo atslēgu, izpildiet, noņemiet no koda, redeploy). Pēc tam atjauniniet URL booking-modal.html.' 
        }, headers);
      }

      console.log('Stripe secret loaded for verify (prefix: ' + stripeSecret.substring(0,8) + '..., source: ' + (PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY') ? 'PropertiesService' : 'FALLBACK') + ')');

      const sessionId = params.sessionId;
      if (!sessionId) {
        return createJsonOutputWithHeaders({ success: false, error: 'Trūkst session ID.' }, headers);
      }

      try {
        // Retrieve the Checkout session to verify payment
        const getUrl = 'https://api.stripe.com/v1/checkout/sessions/' + sessionId;
        const sessionResp = UrlFetchApp.fetch(getUrl, {
          method: 'get',
          headers: { Authorization: 'Bearer ' + stripeSecret },
          muteHttpExceptions: true
        });
        const responseCode = sessionResp.getResponseCode();
        const responseText = sessionResp.getContentText();
        let session;
        try { session = JSON.parse(responseText); } catch (p) { session = {}; }

        if (responseCode !== 200) {
          return createJsonOutputWithHeaders({ success: false, error: 'Stripe sesijas nolasīšana neizdevās (HTTP ' + responseCode + '): ' + responseText }, headers);
        }
        if (session.payment_status !== 'paid') {
          return createJsonOutputWithHeaders({ success: false, error: 'Maksājums nav apstiprināts.' }, headers);
        }

        // Rebuild booking params from metadata
        const meta = session.metadata || {};
        const bookingParams = {
          serviceKey: meta.serviceKey,
          serviceName: meta.serviceName || 'Pakalpojums',
          date: meta.date,
          time: meta.time,
          durationHours: meta.durationHours || 3,
          name: meta.name,
          phone: meta.phone,
          email: meta.email || (session.customer_details ? session.customer_details.email : ''),
          location: meta.location,
          notes: meta.notes,
          m2: meta.m2 || null
        };

        // Call the existing booking creation logic (we'll simulate by calling internal or duplicate minimal)
        // For simplicity, duplicate the core creation here (or refactor later)
        // Use the same startTime parsing etc.

        var startTime;
        var endTime;
        if (bookingParams.date && bookingParams.time) {
          var durationH = parseFloat(bookingParams.durationHours) || 3;
          startTime = parseDateTime(bookingParams.date, bookingParams.time);
          endTime = new Date(startTime.getTime() + durationH * 60 * 60 * 1000);
        } else {
          return createJsonOutputWithHeaders({ success: false, error: 'Trūkst datuma/laika.' }, headers);
        }

        // Defensive 12h notice check (client should have enforced, but payment already happened so we log+proceed if violated; still check conflict)
        var noticeHrsV = Math.max( (NOTICE_HOURS[bookingParams.serviceKey] || 0), 12 );
        var serverNowV = new Date();
        var rigaNowStrV = serverNowV.toLocaleString('en-US', { timeZone: CONFIG.TIMEZONE });
        var rigaNowV = new Date(rigaNowStrV);
        var minAllowedStartV = new Date( rigaNowV.getTime() + noticeHrsV * 60 * 60 * 1000 );
        if (startTime < minAllowedStartV) {
          console.warn('Stripe paid booking startTime is <12h notice window. Proceeding to create event because payment succeeded. start=' + startTime);
          // Do not block paid booking; owner can handle manually if needed.
        }

        if (hasConflict(startTime, endTime)) {
          return createJsonOutputWithHeaders({ success: false, error: 'Šis laiks vairs nav pieejams.' }, headers);
        }

        var title = (bookingParams.serviceName || 'Pakalpojums') + ' - ' + bookingParams.name;
        var desc = 'Klients: ' + bookingParams.name + '\n' +
                   'Tālrunis: ' + bookingParams.phone + '\n' +
                   'E-pasts: ' + (bookingParams.email || '') + '\n' +
                   'Vieta: ' + bookingParams.location + '\n' +
                   'Piezīmes: ' + (bookingParams.notes || '') + '\n' +
                   'Stripe Session: ' + sessionId + ' (apmaksāts)\n' +
                   'BOOKING_SOURCE: stripe';

        var createdEvent = CONFIG.CALENDAR.createEvent(title, startTime, endTime, {
          description: desc,
          location: bookingParams.location
        });

        var eventId = createdEvent ? createdEvent.getId() : '';

        CacheService.getScriptCache().remove('busy_times_cache');

        var emailData = {
          serviceName: bookingParams.serviceName || 'Pakalpojums',
          name: bookingParams.name,
          phone: bookingParams.phone,
          email: bookingParams.email,
          location: bookingParams.location,
          notes: bookingParams.notes,
          date: bookingParams.date,
          time: bookingParams.time
        };

        try {
          sendBookingConfirmationEmail(emailData, bookingParams.durationHours || 3, startTime, eventId);
        } catch (e) {
          console.error('Email failed after Stripe booking:', e);
        }

        return createJsonOutputWithHeaders({ success: true, paid: true }, headers);

      } catch (e) {
        return createJsonOutputWithHeaders({ success: false, error: 'Stripe verifikācijas kļūda: ' + e.toString() }, headers);
      }
    }

    if (params.action === 'getBusyTimes') {
      var cache = CacheService.getScriptCache();
      var cached = cache.get("busy_times_cache");
      if (cached != null) {
        return createJsonOutputWithHeaders(cached, headers);
      }

      // Reuse the shared getBusyTimes (safe Riga TZ parsing + buffer + extra search window).
      // This keeps busy data consistent between doGet/doPost and avoids duplication.
      var busy = getBusyTimes(params.start, params.end);

      var responseObj = { success: true, busy: busy };
      var payload = JSON.stringify(responseObj);
      cache.put("busy_times_cache", payload, 60);

      return createJsonOutputWithHeaders(responseObj, headers);
    }

    if (params.action === 'createBooking') {
      var cal = CalendarApp.getDefaultCalendar();

      // === PROPER EUROPE/RIGA TIME HANDLING ===
      // We prefer date + time + durationHours (sent by frontend) over the UTC ISO strings
      // to avoid the common UTC vs Riga timezone shift bug.
      var startTime;
      var endTime;

      if (params.date && params.time) {
        // Best path: build dates correctly in Europe/Riga
        var durationH = parseFloat(params.durationHours) || 3;
        startTime = parseDateTime(params.date, params.time);
        endTime   = new Date(startTime.getTime() + durationH * 60 * 60 * 1000);
      } else if (params.startTime && params.endTime) {
        // Fallback for old clients (still better than nothing)
        startTime = new Date(params.startTime);
        endTime   = new Date(params.endTime);
      } else {
        // Last resort – should never happen
        throw new Error("Missing date/time information for booking");
      }

      // === NOTICE PERIOD CHECK (at least 12 hours in advance for ALL services) ===
      // Owner needs preparation time. Enforced on server to prevent bypass.
      var noticeHrs = Math.max(NOTICE_HOURS[params.serviceKey] || 0, 12);
      var serverNow = new Date();
      // Align "now" to Europe/Riga so comparison with client-provided startTime (parsed as Riga wall time) is fair.
      var rigaNowStr = serverNow.toLocaleString('en-US', { timeZone: CONFIG.TIMEZONE });
      var rigaNow = new Date(rigaNowStr);
      var minAllowedStart = new Date( rigaNow.getTime() + noticeHrs * 60 * 60 * 1000 );
      if (startTime < minAllowedStart) {
        return createJsonOutputWithHeaders({ 
          success: false, 
          error: "Rezervāciju var veikt tikai vismaz 12 stundas iepriekš (sagatavošanās laikam)." 
        }, headers);
      }

      // Special restriction for the 8-hour chemical service:
      // User works 9:00–18:00, so only 9:00 start time is allowed (ends at 17:00).
      // Any later start time would go past 18:00.
      if (params.serviceKey === 'detalizeta-kimiska-apstrade-120') {
        var startHour = startTime.getHours();
        var startMinute = startTime.getMinutes();
        if (!(startHour === 9 && startMinute === 0)) {
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: "Šim pakalpojumam (6–8 stundas) ir pieejams tikai sākuma laiks 9:00." 
          }, headers);
        }
      }

      // Special restriction for Standarta salona tīrīšana (4 hours):
      // Block late start times so the job finishes by 18:00 (with 1h break).
      // Same rule every day (user works every day).
      if (params.serviceKey === 'auto-salona-tirisana-60') {
        var startHour = startTime.getHours();
        var startMinute = startTime.getMinutes();
        var isLate = (startHour === 15) || (startHour === 16 && startMinute === 30) || (startHour === 18);
        if (isLate) {
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: "Šim pakalpojumam (4 stundas) nav pieejami vēlie laiki (no 15:00)." 
          }, headers);
        }
      }

      // Special restriction for Standarta virsbūves tīrīšana (1 hour):
      // Same rule every day: only block 18:00 (1h job starting at 18:00 finishes at 19:00).
      if (params.serviceKey === 'standarta-auto-arpuses-tirisana') {
        var startHour = startTime.getHours();
        var startMinute = startTime.getMinutes();
        if (startHour === 18 && startMinute === 0) {
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: "Šim pakalpojumam (1 stunda) nav pieejams laiks 18:00." 
          }, headers);
        }
      }

      // Special restriction for Detalizētā virsbūves tīrīšana (2.5 hours):
      // Same rule every day as the 4h service: block late start times (15:00+) 
      // so the job finishes by 18:00 with 1h break.
      if (params.serviceKey === 'auto-arpuses-detalizeta-tirisana-45') {
        var startHour = startTime.getHours();
        var startMinute = startTime.getMinutes();
        var isLate = (startHour === 15) || (startHour === 16 && startMinute === 30) || (startHour === 18);
        if (isLate) {
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: "Šim pakalpojumam (2.5 stundas) nav pieejami vēlie laiki (no 15:00)." 
          }, headers);
        }
      }

      // Special restriction for Mēbeļu ķīmiskā tīrīšana (2 hours):
      // Same rule every day: only block 18:00 (2h job starting at 18:00 finishes at 20:00).
      if (params.serviceKey === 'mebelu-kimiska-tirisana') {
        var startHour = startTime.getHours();
        var startMinute = startTime.getMinutes();
        if (startHour === 18 && startMinute === 0) {
          return createJsonOutputWithHeaders({ 
            success: false, 
            error: "Šim pakalpojumam (2 stundas) nav pieejams laiks 18:00." 
          }, headers);
        }
      }

      // === CONFLICT CHECK (prevents double bookings) ===
      if (hasConflict(startTime, endTime)) {
        return createJsonOutputWithHeaders({ 
          success: false, 
          error: "Šis laiks jau ir aizņemts. Lūdzu izvēlieties citu laiku." 
        }, headers);
      }

      var title = params.serviceName + " - " + params.name;
      var desc  = "Klients: " + params.name + "\n" +
                  "Tālrunis: " + params.phone + "\n" +
                  "E-pasts: " + (params.email || '') + "\n" +
                  "Vieta: " + params.location + "\n" +
                  "Piezīmes: " + (params.notes || "") + "\n" +
                  "BOOKING_SOURCE: website";

      var createdEvent = cal.createEvent(title, startTime, endTime, {
        description: desc,
        location: params.location
      });

      var eventId = createdEvent ? createdEvent.getId() : '';

      CacheService.getScriptCache().remove("busy_times_cache");

      var emailData = {
        serviceName: params.serviceName,
        name: params.name,
        phone: params.phone,
        email: params.email,
        location: params.location,
        notes: params.notes,
        date: params.date,
        time: params.time
      };

      try {
        sendBookingConfirmationEmail(emailData, params.durationHours || 3, startTime, eventId);
      } catch (e) {
        console.error('Email failed after booking:', e);
      }

      return createJsonOutputWithHeaders({ success: true }, headers);
    }

    if (params.action === 'createConsultation') {
      // Timed consultation booking for "Mājaslapu izstrāde uzņēmumiem" (now uses date+time + real Calendar event like other services)
      const name = params.name || 'Nezināms';
      const email = params.email || '';
      const phone = params.phone || '';
      const location = params.location || '';
      const notes = params.notes || '';
      const serviceName = params.serviceName || 'Mājaslapu izstrāde uzņēmumiem';

      var startTime = null;
      var endTime = null;
      var eventId = '';
      var hasSlot = params.date && params.time;

      if (hasSlot) {
        var cal = CalendarApp.getDefaultCalendar();
        var durationH = parseFloat(params.durationHours) || 1;
        startTime = parseDateTime(params.date, params.time);
        endTime = new Date(startTime.getTime() + durationH * 60 * 60 * 1000);

        // 12h advance notice (same as all services)
        var noticeHrs = 12;
        var serverNow = new Date();
        var rigaNowStr = serverNow.toLocaleString('en-US', { timeZone: CONFIG.TIMEZONE });
        var rigaNow = new Date(rigaNowStr);
        var minAllowedStart = new Date(rigaNow.getTime() + noticeHrs * 60 * 60 * 1000);
        if (startTime < minAllowedStart) {
          return createJsonOutputWithHeaders({
            success: false,
            error: "Rezervāciju var veikt tikai vismaz 12 stundas iepriekš (sagatavošanās laikam)."
          }, headers);
        }

        var title = 'Konsultācija: ' + serviceName + ' - ' + name;
        var desc = 'KONZULTĀCIJA MĀJASLAPU IZSTRĀDEI UZŅĒMUMIEM\n\n' +
                   'Klients: ' + name + '\n' +
                   'Tālrunis: ' + phone + '\n' +
                   'E-pasts: ' + (email || '') + '\n' +
                   'Vieta: ' + location + '\n' +
                   'Piezīmes: ' + (notes || '') + '\n' +
                   'BOOKING_SOURCE: website_consultation';

        var createdEvent = cal.createEvent(title, startTime, endTime, {
          description: desc,
          location: location
        });
        eventId = createdEvent ? createdEvent.getId() : '';

        CacheService.getScriptCache().remove('busy_times_cache');
      }

      try {
        // Business notification (includes slot if booked)
        var businessBody = 'Jauna konsultācijas rezervācija par mājaslapu izstrādi.\n\n' +
          'Klients: ' + name + '\n' +
          'E-pasts: ' + email + '\n' +
          'Tālrunis: ' + phone + '\n' +
          'Atrašanās vieta: ' + location + '\n' +
          'Piezīmes: ' + (notes || '-') + '\n' +
          'Pakalpojums: ' + serviceName + '\n';
        if (hasSlot && startTime) {
          businessBody += 'Kad: ' + params.date + ' plkst. ' + params.time + ' (Europe/Riga)\n';
        }
        businessBody += '\nLūdzu sagatavojieties konsultācijai.';

        MailApp.sendEmail({
          to: CONFIG.BUSINESS_EMAIL,
          subject: hasSlot ? ('[Konsultācija rezervēta] ' + serviceName + ' - ' + name) : ('[Konsultācija] ' + serviceName + ' - ' + name),
          body: businessBody,
          name: 'AutoGlancis'
        });

        // Client confirmation email - "consultation is booked"
        if (email) {
          var dayNames = ['Svētdiena', 'Pirmdiena', 'Otrdiena', 'Trešdiena', 'Ceturtdiena', 'Piektdiena', 'Sestdiena'];
          var dayName = '';
          var dateStr = params.date || '';
          if (startTime) {
            dayName = dayNames[startTime.getDay()];
            dateStr = startTime.toLocaleDateString('lv-LV', { day: 'numeric', month: 'long', year: 'numeric' });
          }

          var clientBody = 'Labdien, ' + name + '!\n\n' +
            (hasSlot
              ? ('Jūsu bezmaksas konsultācija par mājaslapu izstrādi uzņēmumiem ir rezervēta!\n\n' +
                 'Kad: ' + (dayName ? dayName + ', ' : '') + dateStr + ' plkst. ' + params.time + ' (Europe/Riga)\n' +
                 'Kur: ' + location + '\n\n' +
                 'Paldies par rezervāciju. Lūdzu esiet pieejams norādītajā laikā.\n' +
                 'Ja nepieciešams mainīt vai atcelt rezervāciju, lūdzu sazinieties ar mums caur WhatsApp (https://wa.me/37125689885) vai zvanot uz +371 2568 9885.')
              : ('Paldies par Jūsu pieprasījumu konsultācijai par mājaslapu izstrādi.\n' +
                 'Mēs sazināsimies ar Jums tuvākajā laikā.\n')) +
            '\nJūsu dati:\n' +
            'Vārds: ' + name + '\n' +
            'E-pasts: ' + email + '\n' +
            'Tālrunis: ' + phone + '\n' +
            'Atrašanās vieta: ' + location + '\n' +
            'Piezīmes: ' + (notes || '-') + '\n\n' +
            'Ar cieņu,\nAutoGlancis komanda';

          MailApp.sendEmail({
            to: email,
            subject: hasSlot
              ? ('Konsultācija rezervēta: ' + (dayName ? dayName + ', ' : '') + dateStr + ' plkst. ' + params.time)
              : 'Paldies par pieprasījumu - AutoGlancis mājaslapu izstrāde',
            body: clientBody,
            name: 'AutoGlancis'
          });
        }
      } catch (e) {
        console.error('Consultation email failed:', e);
      }

      return createJsonOutputWithHeaders({ success: true }, headers);
    }

    return createJsonOutputWithHeaders({ success: false, error: "Unknown action" }, headers);

  } catch (err) {
    return createJsonOutputWithHeaders({ success: false, error: err.toString() }, headers);
  }
}

// Safe helper - setHeaders only works in real Web App context, not when running functions directly in the editor
function createJsonOutputWithHeaders(data, headers) {
  // Avoid double-stringify when data is already a JSON string (e.g. from cache hit path).
  // This was causing "Standarta režīms (reālā pieejamība nav ielādēta)" on every cache hit.
  var jsonStr;
  if (typeof data === 'string') {
    jsonStr = data;
  } else {
    jsonStr = JSON.stringify(data);
  }
  var out = ContentService.createTextOutput(jsonStr);
  out.setMimeType(ContentService.MimeType.JSON);
  if (headers) {
    try {
      out.setHeaders(headers);
    } catch (e) {
      // Expected when running test functions directly in the Apps Script editor.
      // Headers will be applied correctly when the code runs as a deployed Web App.
    }
  }
  return out;
}

function doOptions(e) {
  var headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };
  var out = ContentService.createTextOutput("");
  try {
    out.setHeaders(headers);
  } catch (e) {}
  return out;
}

function doGet(e) {
  const headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };

  if (e.parameter.action === 'getBusyTimes') {
    const start = e.parameter.start || '';
    const end = e.parameter.end || '';
    const busy = getBusyTimes(start, end);
    return jsonResponse({ success: true, busy: busy });
  }

  // Email-based cancellation is permanently disabled to prevent automatic link-scanner cancellations.
  if (e.parameter.action === 'cancelBooking') {
    const disabledHtml = `
      <html>
        <head>
          <meta name="viewport" content="width=device-width, initial-scale=1">
          <title>Rezervācijas atcelšana • AutoGlancis</title>
          <style>
            body { margin:0; font-family: system-ui, -apple-system, sans-serif; background:#0a0a0a; color:#e5e7eb; display:flex; align-items:center; justify-content:center; min-height:100vh; padding:20px; box-sizing:border-box; text-align:center; }
            .card { background:#18181b; border:1px solid #27272a; border-radius:16px; padding:32px 24px; max-width:440px; width:100%; box-shadow:0 8px 30px rgba(0,0,0,0.5); }
            .title { font-size:20px; font-weight:600; margin-bottom:12px; color:#ffffff; }
            .desc { color:#9ca3af; font-size:14px; margin-bottom:22px; line-height:1.6; }
            .btn { display:block; color:white; padding:12px 20px; border-radius:10px; text-decoration:none; font-size:14px; font-weight:600; margin-bottom:10px; }
            .btn-wa { background:#16a34a; }
            .btn-tel { background:#0284c7; }
          </style>
        </head>
        <body>
          <div class="card">
            <div class="title">Rezervācijas maiņa vai atcelšana</div>
            <div class="desc">Automātiskā atcelšana no e-pasta ir atslēgta. Lai mainītu vai atceltu rezervāciju, lūdzu sazinieties ar mums caur WhatsApp vai telefoniski:</div>
            <a href="https://wa.me/37125689885" class="btn btn-wa">Rakstīt WhatsApp (+371 2568 9885)</a>
            <a href="tel:+37125689885" class="btn btn-tel">Zvanīt: +371 2568 9885</a>
          </div>
        </body>
      </html>`;
    return HtmlService.createHtmlOutput(disabledHtml);
  }

  return jsonResponse({
    status: 'AutoGlancis Booking API is running',
    instructions: 'Use action=getBusyTimes or POST a booking. Cancellations are handled via WhatsApp or phone (+371 2568 9885).'
  });
}

// =====================================================
// HELPER FUNCTIONS
// =====================================================

function parseDateTime(dateStr, timeStr) {
  const [year, month, day] = dateStr.split('-').map(Number);
  const [hours, minutes] = timeStr.split(':').map(Number);
  const date = new Date(year, month - 1, day, hours, minutes, 0);
  return new Date(date.toLocaleString('en-US', { timeZone: CONFIG.TIMEZONE }));
}

/**
 * Checks if the proposed booking overlaps with any existing event,
 * taking into account the BUFFER_MINUTES after each existing job.
 * This logic is now consistent with how busy periods are shown on the frontend (getBusyTimes).
 */
function hasConflict(proposedStart, proposedEnd) {
  var bufferMs = CONFIG.BUFFER_MINUTES * 60 * 1000;

  // Query a generous window around the proposed time
  var queryStart = new Date(proposedStart.getTime() - bufferMs - 6 * 60 * 60 * 1000);
  var queryEnd   = new Date(proposedEnd.getTime()   + bufferMs + 6 * 60 * 60 * 1000);

  var events = CONFIG.CALENDAR.getEvents(queryStart, queryEnd);

  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    if (ev.isAllDayEvent()) continue;

    var evStart = ev.getStartTime();
    // Existing job blocks until its end + buffer (same rule as getBusyTimes)
    var evBlockedUntil = new Date(ev.getEndTime().getTime() + bufferMs);

    // Overlap if the proposed booking touches the blocked window of an existing job
    if (proposedStart < evBlockedUntil && proposedEnd > evStart) {
      return true;
    }
  }
  return false;
}

function buildEventDescription(data, durationHours) {
  let desc = `PAKALPOJUMS: ${data.serviceName}\n`;
  desc += `ILGUMS: ${durationHours} stundas\n\n`;
  desc += `KLIENTS:\n`;
  desc += `Vārds: ${data.name}\n`;
  desc += `Tālrunis: ${data.phone}\n`;
  
  if (data.email) {
    desc += `E-pasts: ${data.email}\n`;
  }
  
  desc += `Atrašanās vieta: ${data.location}\n\n`;

  if (data.notes) {
    desc += `PIEZIĻMES NO KLIENTA:\n${data.notes}\n\n`;
  }

  desc += `---\n`;
  desc += `Rezervēts caur autoglancis.lv booking sistēmu\n`;
  desc += `Laiks: ${data.date} ${data.time}`;

  return desc;
}

/**
 * Returns busy time ranges from Google Calendar (for real availability on the website)
 */
function getBusyTimes(startDateStr, endDateStr) {
  try {
    const today = new Date();

    // Use safe Riga-time date construction for the query range
    // This fixes cases where naive new Date("YYYY-MM-DD") misses events due to timezone boundaries.
    let start, end;

    if (startDateStr) {
      start = parseDateTime(startDateStr, "00:00");
    } else {
      start = today;
    }

    if (endDateStr) {
      end = parseDateTime(endDateStr, "23:59");
    } else {
      end = new Date(today.getTime() + 45 * 24 * 60 * 60 * 1000);
    }

    const searchEnd = new Date(end.getTime() + 2 * 24 * 60 * 60 * 1000);
    const events = CONFIG.CALENDAR.getEvents(start, searchEnd);

    return events.map(event => {
      const endTime = event.getEndTime();
      const endWithBuffer = new Date(endTime.getTime() + CONFIG.BUFFER_MINUTES * 60 * 1000);
      
      return {
        start: event.getStartTime().toISOString(),
        end: endWithBuffer.toISOString()
      };
    });
  } catch (err) {
    console.error('Error fetching busy times:', err);
    return [];
  }
}

/**
 * Sends confirmation email to client + copy to business.
 * Cancellations/rescheduling are handled via WhatsApp or phone (+371 2568 9885) only.
 */
function sendBookingConfirmationEmail(data, durationHours, startTime, eventId) {

  try {
    const dayNames = ['Svētdiena', 'Pirmdiena', 'Otrdiena', 'Trešdiena', 'Ceturtdiena', 'Piektdiena', 'Sestdiena'];
    
    // Very safe date handling
    if (!startTime && data.date && data.time) {
      startTime = parseDateTime(data.date, data.time);
    }
    
    let dayName = '';
    let dateStr = data.date || '';
    
    if (startTime) {
      dayName = dayNames[startTime.getDay()];
      dateStr = startTime.toLocaleDateString('lv-LV', { day: 'numeric', month: 'long', year: 'numeric' });
    }

    const subject = `Apstiprinājums: ${data.serviceName} – ${dateStr} plkst. ${data.time}`;

    const contactManageHtml = `
      <div style="margin-top: 16px; padding: 14px; background: #f8f9fa; border: 1px solid #e8eaed; border-radius: 8px; text-align: center;">
        <div style="font-size: 13px; color: #202124; font-weight: 600; margin-bottom: 6px;">
          Nepieciešams mainīt vai atcelt rezervāciju?
        </div>
        <div style="font-size: 12px; color: #5f6368; margin-bottom: 12px;">
          Rezervācijas izmaiņas vai atcelšana iespējama tikai caur WhatsApp vai telefoniski (vismaz 12h iepriekš).
        </div>
        <div>
          <a href="https://wa.me/37125689885" style="display:inline-block; background:#16a34a; color:white; padding:9px 14px; border-radius:6px; text-decoration:none; font-size:13px; font-weight:500; margin:3px;">
            WhatsApp: +371 2568 9885
          </a>
          <a href="tel:+37125689885" style="display:inline-block; background:#1a73e8; color:white; padding:9px 14px; border-radius:6px; text-decoration:none; font-size:13px; font-weight:500; margin:3px;">
            Zvanīt: +371 2568 9885
          </a>
        </div>
      </div>
    `;

    // ============ CLIENT EMAIL (nice design) ============
    const clientHtmlBody = `
      <div style="font-family: Arial, sans-serif; max-width: 580px; margin: 0 auto; background-color: #f5f5f5; padding: 20px;">
        <div style="background: white; border-radius: 8px; padding: 0; box-shadow: 0 1px 3px rgba(0,0,0,0.1); overflow: hidden; max-width: 540px; margin: 0 auto;">
          <div style="background: #f8f9fa; padding: 32px 24px; text-align: center; border-bottom: 1px solid #e8eaed;">
            <div style="width: 48px; height: 48px; background: #34a853; border-radius: 50%; margin: 0 auto 16px; display: flex; align-items: center; justify-content: center;">
              <span style="color: white; font-size: 28px; line-height: 1;">✓</span>
            </div>
            <div style="font-size: 18px; font-weight: 500; color: #202124;">Rezervācija ir apstiprināta</div>
          </div>
          <div style="padding: 0 24px 24px;">
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Ko</div>
              <div style="font-size: 14px; color: #202124;">${data.serviceName} (${durationHours} stundas)</div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Kad</div>
              <div style="font-size: 14px; color: #202124;">${dayName}, ${dateStr} plkst. ${data.time} <span style="color:#5f6368;">(Europe/Riga)</span></div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Kurš</div>
              <div style="font-size: 14px; color: #202124; line-height: 1.5;">
                <strong>AutoGlancis</strong> - Organizators<br>
                <span style="color:#5f6368;">autoglancis@gmail.com</span><br><br>
                <strong>${data.name}</strong> - Klients<br>
                <span style="color:#5f6368;">${data.phone}</span>
              </div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Kur</div>
              <div style="font-size: 14px; color: #202124;">${data.location}</div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Papildu piezīmes</div>
              <div style="font-size: 14px; color: #202124;">${data.notes || '-'}</div>
            </div>
            ${contactManageHtml}
            <div style="padding: 16px 0;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 8px; font-weight: 500;">Lietotņu statuss</div>
              <div style="display:flex; align-items:center; gap:8px;">
                <span style="background:#34a853; color:white; font-size:12px; padding:2px 6px; border-radius:3px;">✓</span>
                <span style="font-size:14px; color:#202124;">Google Calendar</span>
              </div>
            </div>
          </div>
        </div>
        <p style="text-align:center; font-size:12px; color:#5f6368; margin-top:16px;">AutoGlancis • Ventspils • +371 2568 9885</p>
      </div>
    `;

    // Send to customer (only if they provided an email)
    if (data.email && data.email.trim() !== '') {
      MailApp.sendEmail({
        to: data.email,
        subject: subject,
        htmlBody: clientHtmlBody,
        name: 'AutoGlancis'
      });
    }

    // ============ BUSINESS COPY (for you) ============
    const businessHtmlBody = `
      <div style="font-family: Arial, sans-serif; max-width: 580px; margin: 0 auto; background-color: #f5f5f5; padding: 20px;">
        <div style="background: white; border-radius: 8px; padding: 0; box-shadow: 0 1px 3px rgba(0,0,0,0.1); overflow: hidden; max-width: 540px; margin: 0 auto;">
          <div style="background: #1a73e8; padding: 20px 24px; color: white;">
            <div style="font-size: 16px; font-weight: 500;">Jauna rezervācija no mājaslapas</div>
          </div>
          <div style="padding: 0 24px 24px;">
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Ko</div>
              <div style="font-size: 14px; color: #202124;">${data.serviceName} (${durationHours} stundas)</div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Kad</div>
              <div style="font-size: 14px; color: #202124;">${dayName}, ${dateStr} plkst. ${data.time}</div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Klients</div>
              <div style="font-size: 14px; color: #202124; line-height: 1.5;">
                <strong>${data.name}</strong><br>
                <span style="color:#5f6368;">${data.phone}</span><br>
                <span style="color:#5f6368;">${data.email || '-'}</span>
              </div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Kur</div>
              <div style="font-size: 14px; color: #202124;">${data.location}</div>
            </div>
            <div style="padding: 16px 0; border-bottom: 1px solid #f1f3f4;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 4px; font-weight: 500;">Papildu piezīmes</div>
              <div style="font-size: 14px; color: #202124;">${data.notes || '-'}</div>
            </div>
            <div style="padding: 16px 0;">
              <div style="font-size: 12px; color: #5f6368; margin-bottom: 8px; font-weight: 500;">Lietotņu statuss</div>
              <div style="display:flex; align-items:center; gap:8px;">
                <span style="background:#34a853; color:white; font-size:12px; padding:2px 6px; border-radius:3px;">✓</span>
                <span style="font-size:14px; color:#202124;">Google Calendar</span>
              </div>
            </div>
          </div>
        </div>
        <p style="text-align:center; font-size:12px; color:#5f6368; margin-top:16px;">AutoGlancis • Ventspils • +371 2568 9885</p>
      </div>
    `;

    MailApp.sendEmail({
      to: CONFIG.BUSINESS_EMAIL,
      subject: `[Jauna rezervācija] ${data.serviceName} – ${data.name}`,
      htmlBody: businessHtmlBody,
      name: 'AutoGlancis Booking'
    });

  } catch (err) {
    console.error('Email sending failed:', err);
  }
}

function jsonResponse(obj) {
  var headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };
  var out = ContentService.createTextOutput(JSON.stringify(obj));
  out.setMimeType(ContentService.MimeType.JSON);
  try {
    out.setHeaders(headers);
  } catch (e) {}
  return out;
}

/**
 * Test function - run manually in the Apps Script editor
 */
function testCreateBooking() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        serviceKey: 'auto-salona-tirisana-60',
        serviceName: 'Standarta salona tīrīšana',
        date: '2026-06-20',
        time: '09:00',
        durationHours: 4,
        name: 'TEST Klients',
        phone: '+371 1234 5678',
        email: 'autoglancis@gmail.com',
        location: 'Ventspils, TEST iela 1',
        notes: 'Šī ir TEST rezervācija. Droši dzēsiet.'
      })
    }
  };

  const result = doPost(fakeEvent);
  console.log(result.getContent());
}

/**
 * Simple test to force MailApp authorization
 */
function testSendEmail() {
  MailApp.sendEmail({
    to: "autoglancis@gmail.com",
    subject: "TEST - AutoGlancis Email Check",
    htmlBody: "<b>This is a test email from the booking system.</b><br>If you receive this, email sending works."
  });
  console.log("Test email sent to autoglancis@gmail.com");
}

// =====================================================
// STRIPE SETUP FUNCTIONS
// =====================================================

function setupStripeSecretKey() {
  const secretKey = 'YOUR_STRIPE_SECRET_KEY_HERE';
  if (!secretKey || secretKey.indexOf('YOUR_') === 0) {
    console.error('Replace YOUR_STRIPE_SECRET_KEY_HERE with the real sk_live_... SECRET key (the long one starting sk_) before running this setup function. Do NOT use the pk_live_ publishable key here.');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('STRIPE_SECRET_KEY', secretKey);
  console.log('STRIPE_SECRET_KEY has been set successfully in Script Properties (starts with: ' + secretKey.substring(0,8) + '...).');
  console.log('ACTION REQUIRED: Edit this file, put back the placeholder "YOUR_STRIPE_SECRET_KEY_HERE", Save, then Deploy → Manage deployments → Redeploy the Web App.');
}

function setupStripePublishableKey() {
  const pubKey = 'pk_live_51RFtsFJ5RwEYMru3HTTp01PCdPe5C6xux6Err7DBOGFnIqTKnASdX5SzLzLQZTdoxApGqLtLmWUCrR5C5fISXCbf00K77xDN8Z';
  PropertiesService.getScriptProperties().setProperty('STRIPE_PUBLISHABLE_KEY', pubKey);
  console.log('STRIPE_PUBLISHABLE_KEY set (optional for this integration).');
}

function testStripeSecret() {
  const secret = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  if (secret) {
    console.log('STRIPE_SECRET_KEY is set in Properties (starts with: ' + secret.substring(0, 7) + '...)');
  } else {
    console.log('STRIPE_SECRET_KEY NOT in Properties. Use setupStripeSecretKey() (temp paste key, run, then remove from source + redeploy). FALLBACK is also placeholder.');
  }
}

// =====================================================
// CANCELLATION SYSTEM (DISABLED - WHATSAPP / PHONE ONLY)
// =====================================================

/**
 * Legacy trigger handler kept as a safe cleanup stub so any previously installed
 * 15-minute Apps Script trigger removes itself cleanly without sending cancellation emails.
 */
function checkForCancelledBookings() {
  removeCancellationDetectorTriggers();
}
