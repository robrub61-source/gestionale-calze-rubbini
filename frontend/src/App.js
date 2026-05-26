import { useEffect } from "react";

const BACKEND_URL = process.env.REACT_APP_BACKEND_URL;

function App() {
  useEffect(() => {
    // Reindirizza all'applicazione Flask Gestionale Calze Terapeutiche
    window.location.replace(`${BACKEND_URL}/api/`);
  }, []);

  return (
    <div
      style={{
        minHeight: "100vh",
        background: "#fdf9f3",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "Segoe UI, Arial, sans-serif",
        color: "#1f2733",
      }}
      data-testid="redirect-shell"
    >
      <div style={{ textAlign: "center" }}>
        <h2 style={{ color: "#c8102e", marginBottom: 8 }}>Ortopedia Rubbini</h2>
        <p style={{ color: "#5c6773" }}>
          Caricamento Gestionale Calze Terapeutiche...
        </p>
        <p>
          <a
            href={`${BACKEND_URL}/api/`}
            style={{ color: "#1d8db1", fontWeight: 600 }}
            data-testid="open-app-link"
          >
            Apri ora il gestionale →
          </a>
        </p>
      </div>
    </div>
  );
}

export default App;
