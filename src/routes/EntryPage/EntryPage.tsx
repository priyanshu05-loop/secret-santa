import { useState, useEffect } from "react";
import { FaTimes } from "react-icons/fa";
import * as XLSX from "xlsx";

import { allocateSecretSanta } from "../../utils/allocation";
import { encodePayload, SecretSantaPayload } from "../../utils/encoding";
import logo from "../../logo.png";

interface Participant {
  id: string;
  name: string;
  exclusions: string[];
}

interface GeneratedAssignment {
  name: string;
  recipient: string;
  url: string;
}

interface SavedResults {
  eventTitle: string;
  assignments: GeneratedAssignment[];
}

const STORAGE_KEY = "secretSantaAssignments";

// Restore generated results from the current browser tab
const getSavedResults = (): SavedResults => {
  try {
    const saved = sessionStorage.getItem(STORAGE_KEY);

    if (saved) {
      const parsed = JSON.parse(saved);

      if (
        Array.isArray(parsed.assignments) &&
        typeof parsed.eventTitle === "string"
      ) {
        return parsed;
      }
    }
  } catch (error) {
    console.error("Could not restore saved assignments:", error);
  }

  return {
    eventTitle: "",
    assignments: [],
  };
};

export default function EntryPage() {
  const [title, setTitle] = useState("");
  const [description, setDescription] = useState("");

  const [participants, setParticipants] = useState<Participant[]>([]);
  const [newParticipantName, setNewParticipantName] = useState("");

  const [savedResults] = useState<SavedResults>(getSavedResults);

  const [generatedUrls, setGeneratedUrls] = useState<GeneratedAssignment[]>(
    savedResults.assignments,
  );

  const [generatedEventTitle, setGeneratedEventTitle] = useState(
    savedResults.eventTitle,
  );

  const [error, setError] = useState<string | null>(null);
  const [copiedName, setCopiedName] = useState<string | null>(null);

  // Save generated assignments whenever they change
  useEffect(() => {
    if (generatedUrls.length > 0) {
      const data: SavedResults = {
        eventTitle: generatedEventTitle,
        assignments: generatedUrls,
      };

      sessionStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    }
  }, [generatedUrls, generatedEventTitle]);

  // Add participant
  const addParticipant = () => {
    const trimmed = newParticipantName.trim();

    if (!trimmed) return;

    if (
      participants.some((p) => p.name.toLowerCase() === trimmed.toLowerCase())
    ) {
      setError("Participant name must be unique");
      return;
    }

    setParticipants((prev) => [
      ...prev,
      {
        id: Date.now().toString(),
        name: trimmed,
        exclusions: [],
      },
    ]);

    setNewParticipantName("");
    setError(null);
  };

  // Remove participant
  const removeParticipant = (id: string) => {
    const participantToRemove = participants.find((p) => p.id === id);

    setParticipants((prev) => {
      const filtered = prev.filter((p) => p.id !== id);

      return filtered.map((p) => ({
        ...p,
        exclusions: p.exclusions.filter(
          (name) => participantToRemove?.name !== name,
        ),
      }));
    });
  };

  // Toggle exclusions
  const toggleExclusion = (participantId: string, excludedName: string) => {
    setParticipants((prev) =>
      prev.map((p) => {
        if (p.id !== participantId) return p;

        const hasExclusion = p.exclusions.includes(excludedName);

        return {
          ...p,
          exclusions: hasExclusion
            ? p.exclusions.filter((n) => n !== excludedName)
            : [...p.exclusions, excludedName],
        };
      }),
    );
  };

  // Generate Secret Santa assignments
  const handleGenerate = () => {
    setError(null);

    if (!title.trim()) {
      setError("Event title is required");
      return;
    }

    if (participants.length < 2) {
      setError("At least 2 participants are required");
      return;
    }

    const names = participants.map((p) => p.name.toLowerCase());

    if (new Set(names).size !== names.length) {
      setError("All participant names must be unique");
      return;
    }

    for (const p of participants) {
      if (p.exclusions.includes(p.name)) {
        setError(`${p.name} cannot exclude themselves`);
        return;
      }
    }

    const participantNames = participants.map((p) => p.name);

    const exclusionsMap: Record<string, string[]> = {};

    participants.forEach((p) => {
      exclusionsMap[p.name] = p.exclusions;
    });

    const allocation = allocateSecretSanta(participantNames, exclusionsMap);

    if (!allocation) {
      setError(
        "Could not generate a valid allocation. Try adjusting exclusions.",
      );
      return;
    }

    const baseUrl =
      window.location.origin + window.location.pathname.replace(/\/$/, "");

    // Generate individual game links
    const urls: GeneratedAssignment[] = participantNames.map((name) => {
      const payload: SecretSantaPayload = {
        t: title.trim(),
        d: description.trim(),
        g: name,
        r: allocation[name],
      };

      const encoded = encodePayload(payload);

      return {
        name,
        recipient: allocation[name],
        url: `${baseUrl}/play?data=${encoded}`,
      };
    });

    setGeneratedEventTitle(title.trim());
    setGeneratedUrls(urls);

    // Keep generated assignments even after leaving the page
    sessionStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        eventTitle: title.trim(),
        assignments: urls,
      }),
    );
  };

  // Copy individual game link
  const copyToClipboard = async (url: string, name: string) => {
    try {
      await navigator.clipboard.writeText(url);
      setCopiedName(name);

      setTimeout(() => {
        setCopiedName((current) => (current === name ? null : current));
      }, 2000);
    } catch (error) {
      setError("Unable to copy link. Please copy it manually.");
    }
  };

  // Preview individual game
  const previewUrl = (url: string) => {
    window.open(url, "_blank", "noopener,noreferrer");
  };

  // Download Excel with clickable game links
  const downloadExcel = () => {
    if (generatedUrls.length === 0) return;

    const worksheet = XLSX.utils.aoa_to_sheet([
      ["SECRET SANTA ASSIGNMENTS"],
      ["Event Name", generatedEventTitle],
      ["Total Participants", generatedUrls.length],
      [],
      ["Secret Santa", "Assigned Recipient", "Game Link"],
      ...generatedUrls.map((item) => [item.name, item.recipient, "OPEN GAME"]),
    ]);

    // Make each game link clickable in Excel
    generatedUrls.forEach((item, index) => {
      const cellAddress = XLSX.utils.encode_cell({
        r: index + 5,
        c: 2,
      });

      const cell = worksheet[cellAddress];

      if (cell) {
        cell.l = {
          Target: item.url,
          Tooltip: `Play Secret Santa as ${item.name}`,
        };
      }
    });

    // Excel column widths
    worksheet["!cols"] = [{ wch: 25 }, { wch: 25 }, { wch: 35 }];

    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(workbook, worksheet, "Secret Santa");

    const safeTitle = generatedEventTitle.replace(/[^a-z0-9]/gi, "_");

    XLSX.writeFile(workbook, `${safeTitle}_Assignments.xlsx`);
  };

  // Clear saved results
  const clearSavedAssignments = () => {
    const confirmed = window.confirm(
      "Are you sure you want to delete all saved Secret Santa assignments? Download your Excel file first if you need a backup.",
    );

    if (!confirmed) return;

    sessionStorage.removeItem(STORAGE_KEY);

    setGeneratedUrls([]);
    setGeneratedEventTitle("");
    setCopiedName(null);
    setError(null);
  };

  return (
    <div className="min-h-screen p-4 pb-8">
      <div className="max-w-2xl mx-auto">
        {/* Header */}
        <div className="text-center mb-8">
          <img
            src={logo}
            alt="Secret Santa"
            className="mx-auto"
            style={{
              maxWidth: "150px",
              border: "5px solid #ffffff",
              width: "100%",
              height: "auto",
              display: "block",
            }}
          />
        </div>

        {/* Entry Form */}
        <div className="pixel-frame mb-6">
          <h2 className="text-xs md:text-sm mb-6 text-center uppercase">
            Event Details
          </h2>

          <div className="mb-6">
            <label className="block text-xs mb-3 uppercase">
              Event Title *
            </label>

            <input
              type="text"
              className="pixel-input"
              value={title}
              onChange={(e) => setTitle(e.target.value.toUpperCase())}
              placeholder="CHRISTMAS 2025"
            />
          </div>

          <div className="mb-6">
            <label className="block text-xs mb-3 uppercase">Description</label>

            <textarea
              className="pixel-textarea"
              value={description}
              onChange={(e) => setDescription(e.target.value.toUpperCase())}
              placeholder="OPTIONAL EVENT DESCRIPTION..."
            />
          </div>
        </div>

        {/* Participants */}
        <div className="pixel-frame mb-6">
          <h2 className="text-xs md:text-sm mb-6 text-center uppercase">
            Participants
          </h2>

          <div className="mb-6 flex gap-3">
            <input
              type="text"
              className="pixel-input flex-1"
              value={newParticipantName}
              onChange={(e) =>
                setNewParticipantName(e.target.value.toUpperCase())
              }
              onKeyDown={(e) => e.key === "Enter" && addParticipant()}
              placeholder="ENTER NAME..."
            />

            <button
              className="pixel-button pixel-button-christmas"
              onClick={addParticipant}
            >
              Add
            </button>
          </div>

          {participants.length > 0 && (
            <div className="space-y-6">
              {participants.map((participant) => (
                <div
                  key={participant.id}
                  className="border-6 border-black p-6 bg-white"
                >
                  <div className="flex items-center justify-between mb-6">
                    <span className="text-xs font-bold uppercase">
                      {participant.name}
                    </span>

                    <button
                      className="pixel-button-remove"
                      onClick={() => removeParticipant(participant.id)}
                    >
                      <FaTimes />
                    </button>
                  </div>

                  {participants.length > 1 && (
                    <div className="mt-6 pt-4 border-t-4 border-gray-200">
                      <label className="text-xs block mb-4 uppercase">
                        Exclude:
                      </label>

                      <div className="flex flex-wrap gap-4">
                        {participants
                          .filter((p) => p.id !== participant.id)
                          .map((p) => (
                            <label
                              key={p.id}
                              className="flex items-center gap-3 cursor-pointer"
                            >
                              <input
                                type="checkbox"
                                className="pixel-checkbox"
                                checked={participant.exclusions.includes(
                                  p.name,
                                )}
                                onChange={() =>
                                  toggleExclusion(participant.id, p.name)
                                }
                              />

                              <span className="text-xs">{p.name}</span>
                            </label>
                          ))}
                      </div>
                    </div>
                  )}
                </div>
              ))}
            </div>
          )}

          {participants.length > 0 && (
            <p className="text-xs text-center mt-5 uppercase">
              Total Participants: {participants.length}
            </p>
          )}
        </div>

        {/* Error Message */}
        {error && (
          <div className="pixel-frame mb-6 bg-red-600 text-white border-red-800">
            <p className="text-xs text-center uppercase">{error}</p>
          </div>
        )}

        {/* Generate Button */}
        <div className="mb-6">
          <button
            className="pixel-button pixel-button-christmas text-sm w-full px-8 py-4"
            onClick={handleGenerate}
          >
            Generate Secret Santa
          </button>
        </div>

        {/* Generated URLs */}
        {generatedUrls.length > 0 && (
          <div className="pixel-frame">
            <h2 className="text-xs md:text-sm mb-3 text-center uppercase">
              🎄 Generated Links 🎄
            </h2>

            <p className="text-xs text-center mb-6 uppercase">
              {generatedEventTitle}
              {" • "}
              {generatedUrls.length} Participants
            </p>

            {/* Excel Download */}
            <div className="mb-6 space-y-3">
              <button
                className="pixel-button pixel-button-christmas w-full py-4"
                onClick={downloadExcel}
              >
                📥 DOWNLOAD EXCEL ASSIGNMENTS
              </button>

              <p className="text-xs text-center text-gray-600">
                Download all participants, recipients and clickable game links.
              </p>

              <button
                className="pixel-button pixel-button-secondary w-full"
                onClick={clearSavedAssignments}
              >
                🗑 CLEAR SAVED ASSIGNMENTS
              </button>
            </div>

            <div className="space-y-6">
              {generatedUrls.map(({ name, recipient, url }) => (
                <div key={name} className="border-6 border-black p-5 bg-white">
                  <div className="mb-4">
                    <span className="text-xs font-bold block mb-2 uppercase">
                      Santa: {name}
                    </span>

                    <span className="text-xs block mb-3 uppercase text-green-700">
                      Assigned To: {recipient}
                    </span>

                    <div className="bg-gray-100 p-4 border-4 border-black break-all">
                      <code className="text-xs">{url}</code>
                    </div>
                  </div>

                  <div className="flex gap-3">
                    <button
                      className="pixel-button flex-1 text-xs"
                      onClick={() => copyToClipboard(url, name)}
                    >
                      {copiedName === name ? "COPIED ✓" : "COPY"}
                    </button>

                    <button
                      className="pixel-button pixel-button-secondary flex-1 text-xs"
                      onClick={() => previewUrl(url)}
                    >
                      PREVIEW
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
