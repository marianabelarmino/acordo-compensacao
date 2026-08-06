import { supabase } from "./supabaseClient";

export const storage = {
  async get(key) {
    const { data, error } = await supabase
      .from("app_state")
      .select("value")
      .eq("key", key)
      .maybeSingle();
    if (error) {
      console.error("storage.get", key, error);
      return null;
    }
    return data ? { value: data.value } : null;
  },

  async set(key, value) {
    const { error } = await supabase.from("app_state").upsert({ key, value });
    if (error) {
      console.error("storage.set", key, error);
      throw error;
    }
    return { key, value };
  },
};
