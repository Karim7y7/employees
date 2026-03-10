
import { createClient } from '@supabase/supabase-js';

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL;
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

// Only create the client if we have credentials to avoid "supabaseUrl is required" error
export const supabase = (
  !!supabaseUrl && 
  !!supabaseAnonKey && 
  supabaseUrl !== 'https://your-project.supabase.co' &&
  !supabaseUrl.includes('your-project')
) ? createClient(supabaseUrl, supabaseAnonKey) : null;

// Helper to check if Supabase is configured with real values
export const isSupabaseConfigured = () => {
  return !!supabase;
};
