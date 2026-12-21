/* ===========================================================================
 * QTP Email Signature - SETTINGS
 * Entra app registration IDs are public identifiers, not passwords.
 * Set debug to true only when troubleshooting (shows a status bar in emails).
 *
 * REGIONS: each user's region code comes from extensionAttribute1 in AD
 * (UK, IE, NI, AU, NZ, US, SCAN = Nordic, ROW = rest of world, DE, FR, ES).
 * Blank or unknown = plain English signature with NO banner, whatever is set below.
 * A region picks a language, and can have its own banner. If a region has no
 * banner, the language's banner is used (people with a region only). Leave a banner image "" for none.
 * Banner dates are optional (YYYY-MM-DD): the banner only shows between them.
 *
 * NOTICE: a short line of text (e.g. holiday closing times) shown to EVERYONE,
 * including people with no region, in their language, in noticeColor.
 * Dates work the same as banners. Leave text "" for no notice.
 *
 * SEASONAL: a greeting line (e.g. Christmas wishes) shown to EVERYONE above the
 * notice, in their language, in seasonalColor. Put *stars* around words to make them bold.
 * In notice and seasonal text, \n starts a new line.
 *
 * USERS: settings for one person, by their email address in lower case.
 * extraEmail adds a second email line (e.g. a shared mailbox) under their own.
 * skip: true means the add-in does nothing for them, so they keep their own signature.
 * showEmail shows that address in their signature instead of their own (e.g. hr@qtponline.com).
 * =========================================================================== */
var QTP_CONFIG = {
  clientId: "a00cd247-1787-4d02-8e04-cf6c78b4b97b",
  tenantId: "b73b9b2a-a7fc-4c9f-9d57-8d365245b184",
  logoUrl: "https://148774392.fs1.hubspotusercontent-eu1.net/hubfs/148774392/QTP%20Signature.png",
  debug: true,

  regionAttribute: "extensionAttribute1",
  whatsappAttribute: "extensionAttribute2",  // WhatsApp number; blank in AD = no WhatsApp line
  noticeColor: "#c00000",

  users: {
    "lindsey.lacey@qtponline.com": { extraEmail: "worldwide@qtponline.com" },
    "allen.buckley@qtponline.com": { skip: true },
    "sharon.buckley@qtponline.com": { skip: true },
    "martina.kutalkova@qtponline.com": { showEmail: "hr@qtponline.com" }
  },

  seasonalColor: "#2b3990",

  regions: {
    UK:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    IE:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    NI:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    AU:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    NZ:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    US:   { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    SCAN: { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    ROW:  { language: "en", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    DE:   { language: "de", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    FR:   { language: "fr", banner: { image: "", link: "", alt: "", from: "", to: "" } },
    ES:   { language: "es", banner: { image: "", link: "", alt: "", from: "", to: "" } }
  },

  languages: {
    en: {
      greeting: "Best Regards,",
      labels: { email: "Email:", ext: "Ext.:", tel: "Tel:", mob: "Mob:", whatsapp: "WhatsApp:" },
      website: "https://www.qtponline.com/",
      websiteText: "qtponline.com",
      seasonal: { text: "Wishing you a *Peaceful Christmas* and a *Prosperous New Year*", from: "2026-12-16", to: "2027-01-08" },
      notice: { text: "We will be closed from Wed 23rd December at 5pm.\nReopening on Mon 4th January 2027, 8am (GMT).", from: "2026-12-16", to: "2027-01-03" },
      banner: { image: "", link: "", alt: "", from: "", to: "" },
      disclaimer: "This email and any attachments are for authorised use by the intended recipient(s) only. It may contain proprietary material, confidential information and/or be subject to legal privilege. It should not be copied, disclosed to, retained or used by any other party. If you are not an intended recipient then please promptly delete this email and any attachments and all copies, and inform the sender. Thank you.<br>Original equipment manufacturer names and part numbers are quoted for reference purposes only and are not intended to infer that our replacement parts are used as original equipment. Please consider the environment before printing this email."
    },
    de: {
      greeting: "Mit freundlichen Grüßen,",
      labels: { email: "E-Mail:", ext: "Durchwahl:", tel: "Tel.:", mob: "Mobil:", whatsapp: "WhatsApp:" },
      website: "https://www.qtponline.de/",
      websiteText: "qtponline.de",
      seasonal: { text: "Wir wünschen Ihnen *frohe Weihnachten* und ein *erfolgreiches neues Jahr*", from: "2026-12-16", to: "2027-01-08" },
      notice: { text: "Wir sind ab Mittwoch, 23. Dezember, 17:00 Uhr geschlossen.\nAb Montag, 4. Januar 2027, 8:00 Uhr (GMT) sind wir wieder für Sie da.", from: "2026-12-16", to: "2027-01-03" },
      banner: { image: "", link: "", alt: "", from: "", to: "" },
      disclaimer: "Diese E-Mail und alle Anhänge sind ausschließlich für den/die vorgesehenen Empfänger bestimmt. Sie kann geschütztes Material, vertrauliche Informationen und/oder rechtlich privilegierte Inhalte enthalten. Sie darf von Dritten weder kopiert, weitergegeben, aufbewahrt noch verwendet werden. Wenn Sie nicht der vorgesehene Empfänger sind, löschen Sie bitte diese E-Mail samt Anhängen und allen Kopien umgehend und benachrichtigen Sie den Absender. Vielen Dank.<br>Namen von Erstausrüstern (OEM) und deren Teilenummern dienen ausschließlich zu Referenzzwecken und bedeuten nicht, dass unsere Ersatzteile als Erstausrüstung verwendet werden. Bitte denken Sie an die Umwelt, bevor Sie diese E-Mail ausdrucken."
    },
    fr: {
      greeting: "Cordialement,",
      labels: { email: "E-mail :", ext: "Poste :", tel: "Ligne Directe :", mob: "Mobile :", whatsapp: "WhatsApp :" },
      surnameUpper: true,
      website: "https://www.qtponline.fr/",
      websiteText: "qtponline.fr",
      seasonal: { text: "Nous vous souhaitons un *joyeux Noël* et une *bonne et heureuse année*", from: "2026-12-16", to: "2027-01-08" },
      notice: { text: "Nous serons fermés à partir du mercredi 23 décembre à 17h.\nRéouverture le lundi 4 janvier 2027 à 8h (GMT).", from: "2026-12-16", to: "2027-01-03" },
      banner: { image: "", link: "", alt: "", from: "", to: "" },
      disclaimer: "Cet e-mail et ses pièces jointes sont destinés exclusivement au(x) destinataire(s) prévu(s). Il peut contenir des éléments protégés, des informations confidentielles et/ou couvertes par le secret professionnel. Il ne doit pas être copié, divulgué, conservé ou utilisé par un tiers. Si vous n'êtes pas le destinataire prévu, veuillez supprimer immédiatement cet e-mail, ses pièces jointes et toutes leurs copies, et en informer l'expéditeur. Merci.<br>Les noms des fabricants d'origine (OEM) et leurs références sont cités uniquement à titre indicatif et ne signifient pas que nos pièces de rechange sont utilisées en première monte. Merci de penser à l'environnement avant d'imprimer cet e-mail."
    },
    es: {
      greeting: "Saludos cordiales,",
      labels: { email: "Correo:", ext: "Ext.:", tel: "Tel.:", mob: "Móvil:", whatsapp: "WhatsApp:" },
      website: "https://www.qtponline.es/",
      websiteText: "qtponline.es",
      seasonal: { text: "Le deseamos una *Feliz Navidad* y un *próspero Año Nuevo*", from: "2026-12-16", to: "2027-01-08" },
      notice: { text: "Estaremos cerrados a partir del miércoles 23 de diciembre a las 17:00.\nReabrimos el lunes 4 de enero de 2027 a las 8:00 (GMT).", from: "2026-12-16", to: "2027-01-03" },
      banner: { image: "", link: "", alt: "", from: "", to: "" },
      disclaimer: "Este correo electrónico y sus archivos adjuntos están destinados exclusivamente a su(s) destinatario(s) autorizado(s). Puede contener material protegido, información confidencial y/o sujeta a secreto profesional. No debe ser copiado, divulgado, conservado ni utilizado por terceros. Si usted no es el destinatario previsto, elimine inmediatamente este correo, sus archivos adjuntos y todas sus copias, e informe al remitente. Gracias.<br>Los nombres de los fabricantes de equipos originales (OEM) y sus referencias se indican únicamente a título orientativo y no implican que nuestras piezas de repuesto se utilicen como equipo original. Por favor, piense en el medio ambiente antes de imprimir este correo."
    }
  }
};
/* ========================== END OF SETTINGS =============================== */
