import React, { useEffect, useState } from "react";
import ForgeReconciler, { Text, Button, Stack } from "@forge/react";
import { invoke, view } from "@forge/bridge";

const App = () => {
  const [pageId, setPageId] = useState(null);
  const [loading, setLoading] = useState(false);
  const [msg, setMsg] = useState("Ready");

  useEffect(() => {
    (async () => {
      try {
        const ctx = await view.getContext();
        const id =
          ctx?.extension?.content?.id ||
          ctx?.extension?.context?.contentId ||
          ctx?.content?.id;
        setPageId(id ? String(id) : null);
        setMsg(id ? `Page ID: ${id}` : "No pageId found in context");
      } catch (e) {
        console.error(e);
        setMsg("Failed to get context");
      }
    })();
  }, []);

  const onGenerate = async () => {
    if (!pageId) {
      setMsg("Missing pageId");
      return;
    }
    setLoading(true);
    setMsg("Generating…");
    try {
      const { filename, base64, mime } = await invoke("generate", {
        pageId,
      });
      const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
      const blob = new Blob([bytes], {
        type: mime || "application/octet-stream",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      a.click();
      URL.revokeObjectURL(url);
      setMsg(`Downloaded: ${filename}`);
    } catch (e) {
      console.error(e);
      setMsg(e?.message || "Generate failed");
    } finally {
      setLoading(false);
    }
  };

  return (
    <Stack spacing="space.200">
      <Text>Generate the weekly report as PPT</Text>
      <Text>{msg}</Text>
      <Button
        appearance="primary"
        onClick={onGenerate}
        isDisabled={loading || !pageId}
      >
        {loading ? "Generating…" : "Generate"}
      </Button>
    </Stack>
  );
};

export default App;
ForgeReconciler.render(<App />);
