import React, { useState, useRef, useEffect } from "react";
import { app } from "@microsoft/teams-js";

export default function AuthentaCaptureTab() {
  const [apiKey, setApiKey] = useState<string | null>(localStorage.getItem("authenta_api_key"));
  const [isRecording, setIsRecording] = useState(false);
  const [statusText, setStatusText] = useState("Ready");
  const [showConfigPopup, setShowConfigPopup] = useState(!localStorage.getItem("authenta_api_key"));
  const [inputKey, setInputKey] = useState("");

  const mediaRecorderRef = useRef<MediaRecorder | null>(null);
  const chunksRef = useRef<Blob[]>([]);
  
  const AUTHENTA_BASE_URL = import.meta.env.VITE_AUTHENTA_API_URL ?? "http://localhost:8080";

  useEffect(() => {
    app.initialize().then(() => {
      console.log("Teams Client SDK initialized successfully.");
    });
  }, []);

  const saveApiKey = (e: React.FormEvent) => {
    e.preventDefault();
    if (!inputKey.trim()) return;
    localStorage.setItem("authenta_api_key", inputKey);
    setApiKey(inputKey);
    setShowConfigPopup(false);
    setStatusText("API Credentials configured.");
  };

  const clearCredentials = () => {
    localStorage.removeItem("authenta_api_key");
    setApiKey(null);
    setShowConfigPopup(true);
    setStatusText("Credentials cleared.");
  };

  const executePipelineWorkflow = async () => {
    if (!apiKey) {
      setShowConfigPopup(true);
      return;
    }

    try {
      setStatusText("Initializing hardware camera stream...");
      setIsRecording(true);

      const stream = await navigator.mediaDevices.getUserMedia({
        video: { width: 1280, height: 720, frameRate: { ideal: 24 } },
        audio: false
      });

      const options = { mimeType: "video/webm;codecs=vp8" };
      const recorder = new MediaRecorder(stream, options);
      mediaRecorderRef.current = recorder;
      chunksRef.current = [];

      recorder.ondataavailable = (event) => {
        if (event.data && event.data.size > 0) {
          chunksRef.current.push(event.data);
        }
      };

      recorder.onstop = async () => {
        setStatusText("Video snapshot complete. Compiling payload metadata...");
        const videoBlob = new Blob(chunksRef.current, { type: "video/webm" });

        // Turn off camera light immediately after capturing
        stream.getTracks().forEach(track => track.stop());

        await handleCloudProcessingPipeline(videoBlob);
      };

      recorder.start();
      setStatusText("Recording 3-second diagnostic buffer...");

      setTimeout(() => {
        if (recorder.state !== "inactive") {
          recorder.stop();
        }
      }, 3000);

    } catch (err) {
      console.error(err);
      setStatusText("Camera initialization rejected. Enable permissions.");
      setIsRecording(false);
    }
  };

  const handleCloudProcessingPipeline = async (videoBlob: Blob) => {
    try {
      setStatusText("Step 1: Registering processing job profile...");
      const jobPayload = {
        inputs: [
          {
            contentType: "video/webm",
            fileName: "capture.webm",
            sizeBytes: videoBlob.size,
            slotName: "original"
          }
        ],
        taskTypeId: "4"
      };

      // Call 1: Create Job & get pre-signed S3 upload link using Bearer Authorization
      const jobResponse = await fetch(`${AUTHENTA_BASE_URL}/api/v1/jobs`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${apiKey}`
        },
        body: JSON.stringify(jobPayload)
      });

      if (!jobResponse.ok) throw new Error(`Job creation failed: ${jobResponse.status}`);
      const jobData = await jobResponse.json();
      
      const jobId = jobData.job?.id || jobData.id || jobData.jobId;

      const uploadUrl = jobData.inputs?.[0]?.uploadUrl || jobData.uploadUrl;

      if (!uploadUrl) throw new Error("Backend did not provide target pre-signed S3 allocation endpoints.");

      // Call 2: Directly upload raw file bytes to S3 via PUT (S3 direct calls do NOT take your internal Bearer Token)
      setStatusText("Step 2: Stream-transferring data to Amazon S3...");
      const s3Response = await fetch(uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Type": "video/webm"
        },
        body: videoBlob
      });

      if (!s3Response.ok) throw new Error(`S3 direct upload asset upload failed: ${s3Response.status}`);

      // Call 3: Finalize the job using Bearer Authorization
      setStatusText("Step 3: Triggering computational core processing execution...");
      const finalizeResponse = await fetch(`${AUTHENTA_BASE_URL}/api/v1/jobs/${jobId}/finalize`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${apiKey}`
        }
      });

      if (!finalizeResponse.ok) throw new Error(`Job confirmation failed: ${finalizeResponse.status}`);
      
      setStatusText("Processing complete! Results are executing asynchronously.");
    } catch (pipelineError: any) {
      console.error(pipelineError);
      setStatusText(`Pipeline workflow dropped: ${pipelineError.message}`);
    } finally {
      setIsRecording(false);
    }
  };

  return (
    <div style={{ padding: "16px", fontFamily: "Segoe UI, sans-serif" }}>
      {showConfigPopup && (
        <div style={{
          border: "1px solid #ccc", padding: "16px", borderRadius: "8px", backgroundColor: "#f9f9f9",
          position: "fixed", top: "20%", left: "5%", right: "5%", zIndex: 1000, boxShadow: "0px 4px 10px rgba(0,0,0,0.1)"
        }}>
          <h3>Authenta Credentials Setup</h3>
          <form onSubmit={saveApiKey}>
            <label style={{ display: "block", marginBottom: "8px" }}>Provide Application API Key / Token:</label>
            <input 
              type="password" 
              value={inputKey} 
              onChange={(e) => setInputKey(e.target.value)}
              placeholder="Paste Bearer token string here" 
              style={{ width: "100%", padding: "8px", boxSizing: "border-box", marginBottom: "12px" }}
            />
            <button type="submit" style={{ padding: "8px 16px", backgroundColor: "#6200EE", color: "white", border: "none", borderRadius: "4px" }}>
              Save Authentication Configuration
            </button>
          </form>
        </div>
      )}

      <div style={{ textAlign: "center", marginTop: "24px" }}>
        <h2>Authenta Diagnostics Panel</h2>
        <div style={{ background: "#eee", padding: "12px", borderRadius: "4px", margin: "16px 0", fontSize: "14px" }}>
          <strong>System Engine Status:</strong> {statusText}
        </div>

        <button 
          onClick={executePipelineWorkflow}
          disabled={isRecording || showConfigPopup}
          style={{
            padding: "16px 32px", fontSize: "16px", fontWeight: "bold",
            backgroundColor: isRecording ? "#ccc" : "#6200EE", color: "white",
            border: "none", borderRadius: "6px", cursor: isRecording ? "not-allowed" : "pointer",
            width: "100%"
          }}
        >
          {isRecording ? "Processing Live Capture Frame..." : "Execute 3s Analysis"}
        </button>

        {!showConfigPopup && (
          <button 
            onClick={clearCredentials}
            style={{ marginTop: "20px", background: "none", border: "none", color: "#d32f2f", textDecoration: "underline", cursor: "pointer" }}
          >
            Modify API Credentials Key
          </button>
        )}
      </div>
    </div>
  );
}
