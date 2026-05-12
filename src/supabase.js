import { createClient } from "@supabase/supabase-js";

// ضع هنا إعدادات Supabase تاعك
const SUPABASE_URL = "https://peiahqfxkonztnchlvvr.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_vVtx33pFoqFHLdIJEGaRdA_GKO8Z_BC";

export const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
