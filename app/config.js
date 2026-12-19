/* KeyStrides settings (all of these are public values and safe to ship in the app).
   Leave supabaseUrl empty to run in on-device mode: no sign-in, no subscription, leads stay on the phone. */
window.KS_CONFIG = {
  supabaseUrl: "",          // Supabase > Project Settings > API > Project URL
  supabaseAnonKey: "",      // Supabase > Project Settings > API > anon public key (never the service_role key)
  revenueCatAndroidKey: ""  // RevenueCat > Project > API keys > Google Play public key (starts with goog_)
};
