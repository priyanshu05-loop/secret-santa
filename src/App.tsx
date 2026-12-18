import { BrowserRouter, Routes, Route } from "react-router-dom";
import EntryPage from "./routes/EntryPage/EntryPage";
import PlayPage from "./routes/PlayPage/PlayPage";

function App() {
  return (
    <BrowserRouter basename={import.meta.env.BASE_URL}>
      <Routes>
        <Route path="/" element={<EntryPage />} />
        <Route path="/play" element={<PlayPage />} />
      </Routes>
    </BrowserRouter>
  );
}

export default App;
