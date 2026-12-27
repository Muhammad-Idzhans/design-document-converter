"use client";
import { fetchM365Task } from "@/lib/m365-stage-c";

import { useEffect, useRef, useState } from "react";
import { Steps, Button, Spin } from "antd";
import { CheckCircleFilled, CloseCircleFilled, LoadingOutlined, MinusCircleFilled } from "@ant-design/icons";
import { useRouter, useParams } from "next/navigation";
import { collectingMessage, overviewPresentation, partialGenerationNotice } from "@/lib/m365-overview-status";

interface ProcessingViewProps {
  generatorType: string; // e.g. "design-document"
  pendingCollection?: boolean;
  pendingError?: string;
  onPendingBack?: () => void;
  // Microsoft 365 pending screen (Stage B, D8): the selected category keys, named by service.
  pendingSelection?: readonly unknown[];
}

export default function ProcessingView({ generatorType, pendingCollection = false, pendingError, onPendingBack,
  pendingSelection = [] }: ProcessingViewProps) {
  const router = useRouter();
  const params = useParams();
  const taskId = params.taskId as string;

  const isEntra = pendingCollection || taskId?.startsWith("entra-");
  const basePath = isEntra ? "/generate/final-config" : `/generate/${generatorType}`;

  // UI Loading Steps
  const [currentStep, setCurrentStep] = useState(0);
  const [isCompleted, setIsCompleted] = useState(false);
  const [hasError, setHasError] = useState(false);
  const [errorMessage, setErrorMessage] = useState("");
  const [stepName, setStepName] = useState("");
  const [entraStage, setEntraStage] = useState("");
  const [entraAiStatus, setEntraAiStatus] = useState("");
  // Microsoft 365: a document generated without a selected service is never shown as fully successful.
  const [partialNotice, setPartialNotice] = useState<string | null>(null);
  // The task did not fail: its status could not be read. The document may still be completed.
  const [statusLost, setStatusLost] = useState(false);
  const missedRef = useRef(0);

  // const designDocumentSteps = [
  //   "Extracting Content & Images",
  //   "Analyzing Architecture Diagrams via Vision AI",
  //   "Orchestrating Document Structure",
  //   "Drafting Markdown Sections",
  //   "Finalizing Word Document Format"
  // ];

  // const finalConfigSteps = [
  //   "Connecting to Azure Tenant",
  //   "Fetching Azure Resources & Configurations",
  //   "Orchestrating Document Structure",
  //   "Drafting Markdown Sections",
  //   "Finalizing Word Document Format"
  // ];

  // A step is complete once the backend's progress reaches its doneAt value
  const designDocumentSteps = [
    { label: "Extracting Content & Images", doneAt: 50 },
    { label: "Analyzing Architecture Diagrams via Vision AI", doneAt: 70 },
    { label: "Orchestrating Document Structure", doneAt: 85 },
    { label: "Drafting Markdown Sections", doneAt: 95 },
    { label: "Finalizing Word Document Format", doneAt: 100 },
  ];

  const finalConfigSteps = [
    { label: "Fetching Azure Resources & Configurations", doneAt: 50 },
    { label: "Writing Service Overviews with AI", doneAt: 85 },
    { label: "Building Word Document", doneAt: 100 },
  ];

  const entraSteps = [
    { label: "Collecting Microsoft 365 Configurations", doneAt: 50 },
    { label: "Writing Microsoft 365 Service Overviews with AI", doneAt: 85 },
    { label: "Building Word Document", doneAt: 100 },
  ];
  const steps = isEntra ? entraSteps : generatorType === "final-config" ? finalConfigSteps : designDocumentSteps;
  const stepsLabels = steps.map((s) => s.label);

  // 1. On Mount: Validate Task ID
  useEffect(() => {
    if (!taskId && !pendingCollection) {
      router.push(basePath);
    }
  }, [taskId, router, basePath, pendingCollection]);

  // // 2. Fake UI Progression (since the backend script blocks synchronously right now)
  // useEffect(() => {
  //   if (isCompleted || hasError) return;

  //   // Slowly increment steps visually up to step 3, wait at step 3 for completion
  //   const timers = generatorType === "final-config" ? [
  //     setTimeout(() => setCurrentStep(1), 3000),
  //     setTimeout(() => setCurrentStep(2), 15000),
  //     setTimeout(() => setCurrentStep(3), 30000),
  //     setTimeout(() => setCurrentStep(4), 70000)
  //   ] : [
  //     setTimeout(() => setCurrentStep(1), 8000),
  //     setTimeout(() => setCurrentStep(2), 25000),
  //     setTimeout(() => setCurrentStep(3), 60000),
  //     setTimeout(() => setCurrentStep(4), 110000)
  //   ];

  //   return () => timers.forEach((t) => clearTimeout(t));
  // }, [isCompleted, hasError]);

  // 3. Polling the FastAPI Backend
  useEffect(() => {
    if (!taskId || pendingCollection || isCompleted || hasError) return;

    const controller = new AbortController();
    let pollingEntra = false;
    // One missed status check says nothing about the document. Only after about 30 seconds without an answer does the page
    // stop waiting. A check only reads: repeating it never generates anything.
    const missed = (reason: string) => {
      missedRef.current += 1;
      if (missedRef.current < 6) return;
      setErrorMessage(`${reason} Your document may still be completed. Check Generation History before you generate it again.`);
      setStatusLost(true);
      setHasError(true);
      clearInterval(pollInterval);
    };
    const poll = async () => {
      if (isEntra && pollingEntra) return;
      pollingEntra = isEntra;
      try {
        const url = isEntra ? `/api/m365/entra/tasks/${encodeURIComponent(taskId)}` : `/api/backend/status/${taskId}`;
        const res = await (isEntra ? fetchM365Task(url, { signal: controller.signal, cache: "no-store" }) : fetch(url));
        if (controller.signal.aborted) return;
        if (!res.ok) {
          if (isEntra) {
            const body = await res.json().catch(() => null);
            if (controller.signal.aborted) return;
            const reason = body?.detail || "The Entra task status could not be loaded.";
            // 404 also follows when the client tenant connection could not be confirmed for this one request.
            if (res.status === 404 || res.status >= 500) return missed(reason);
            setErrorMessage(reason);
            setHasError(true);
            clearInterval(pollInterval);
            return;
          }
          // 6.4: stop polling if the task keeps returning 404 (about 30 seconds)
          if (res.status === 404) {
            missedRef.current += 1;
            if (missedRef.current >= 6) {
              setHasError(true);
              setErrorMessage("This task could not be found. It may have been deleted or the server was restarted.");
              clearInterval(pollInterval);
            }
          }
          return;
        }
        const data = await res.json();
        missedRef.current = 0;
        if (controller.signal.aborted) return;

        // 6.3: drive the stepper from the backend's real progress
        if (isEntra) {
          setEntraStage(data.stage);
          setEntraAiStatus(data.ai_status);
          setPartialNotice(partialGenerationNotice(data.completeness, data.service_failures, data.excluded_categories));
          if (data.stage === "queued") setStepName("Waiting to write the service overviews...");
          if (data.stage === "overview") setStepName("Writing the service overviews...");
          if (data.stage === "render") setStepName("Building the Word document...");
          setCurrentStep(data.stage === "render" ? 2 : 1);
        } else if (data.status === "processing") {
          const progress = Number(data.progress) || 0;
          setCurrentStep(steps.filter((s) => progress >= s.doneAt).length);
          if (data.step_name) setStepName(data.step_name);
        }

        if (data.status === "completed") {
          setIsCompleted(true);
          setCurrentStep(stepsLabels.length); // All done!
          clearInterval(pollInterval);
        }
        else if (data.status === "failed") {
          setHasError(true);
          setErrorMessage(data.error || "Backend pipeline threw an exception.");
          clearInterval(pollInterval);
        }

      } catch (err) {
        if (controller.signal.aborted) return;
        if (isEntra) {
          missed("The Entra task service could not be reached.");
        } else {
          console.warn("Polling error:", err);
        }
      } finally {
        pollingEntra = false;
      }
    };
    const pollInterval = setInterval(poll, 5000);
    if (isEntra) void poll();

    return () => {
      controller.abort();
      clearInterval(pollInterval);
    };
  }, [taskId, pendingCollection, isCompleted, hasError, isEntra]);


  // RENDER HELPERS
  const statusLine = pendingCollection ? collectingMessage(pendingSelection) : stepName;
  const StepItems = stepsLabels.map((title, index) => {
    let icon, status: "wait" | "process" | "finish" | "error" = "wait";

    let description: string | undefined;
    const overview = isEntra && index === 1 ? overviewPresentation(entraAiStatus) : null;
    const overviewIncomplete = overview !== null && overview.tone !== "success";
    const stageComplete = isEntra
      ? !pendingCollection && !hasError && (isCompleted ||
          (index === 0 && ["queued", "overview", "render"].includes(entraStage)) ||
          (index === 1 && entraStage === "render" && overview?.tone === "success"))
      : index < currentStep || isCompleted;
    const stageActive = index === currentStep && (pendingCollection || !isEntra
      || (index === 1 && ["queued", "overview"].includes(entraStage)) || (index === 2 && entraStage === "render"));
    if (overviewIncomplete) {
      // Microsoft 365 only: an unexpected failure is red and AI that is not configured is grey. Complete and partial
      // AI generation are both shown as success.
      status = overview.tone === "error" ? "error" : "finish";
      icon = overview.tone === "error"
        ? <CloseCircleFilled className="text-danger" style={{ fontSize: '24px' }} />
        : <MinusCircleFilled className="text-secondary" style={{ fontSize: '24px' }} />;
      description = overview.description;
    } else if ((hasError || pendingError) && index === currentStep) {
      status = "error";
    }
    else if (stageComplete) {
      status = "finish";
      icon = <CheckCircleFilled className="text-success" style={{ fontSize: '24px' }} />;
    } else if (stageActive) {
      status = "process";
      icon = <Spin indicator={<LoadingOutlined style={{ fontSize: 24 }} spin />} />;
    } else {
      status = "wait";
    }

    return {
      title: <span className={index <= currentStep ? "fw-bold" : "text-muted"}>{title}</span>,
      status,
      icon,
      description,
    };
  });

  return (
    <div className="container-fluid bg-white d-flex flex-grow-1 align-items-center justify-content-center py-5">
      <div
        className="card shadow-lg border-0"
        style={{ width: "100%", maxWidth: "700px", borderRadius: "16px", padding: "50px" }}
      >

        {!hasError && !pendingError ? (
          <>
            <div className="text-center mb-5">
              <h2 className="fw-bold fs-3 text-dark mb-2">{isEntra ? (isCompleted ? (partialNotice ? "Your document is partially complete" : "Your document is ready") : "Preparing your Microsoft 365 document") : "AI is generating your document ..."}</h2>
              {!isEntra && <p className="text-muted">
                {generatorType === "final-config"
                  ? "This may take 1-2 minutes depending on the number of resources selected."
                  : "This may take 3-5 minutes depending on the length of your presentation."}
              </p>}
              {statusLine && !isCompleted && (
                <p className="text-primary small fw-medium mt-2 mb-0">{statusLine}</p>
              )}
            </div>

            <div className="px-md-5 mx-md-4 custom-stepper-wrapper">
              <Steps
                direction="vertical"
                current={currentStep}
                items={StepItems}
                size="default"
              />
            </div>

            {isCompleted && (
              <div className="text-center mt-5 animation-fade-in">
                <Button
                  type="primary"
                  size="large"
                  onClick={() => router.push(`${basePath}/tasks/${taskId}/review`)}
                  style={{
                    height: "50px",
                    padding: "0 40px",
                    fontSize: "16px",
                    fontWeight: "600",
                    borderRadius: "8px",
                    backgroundColor: "#2b5aee"
                  }}
                >
                  Preview Generated Document
                </Button>
              </div>
            )}
          </>
        ) : (
          <div className="text-center py-5">
            <div className="mb-4 text-danger">
              <div style={{ fontSize: "64px", lineHeight: 1, marginBottom: "16px" }}>⚠️</div>
            </div>
            <h3 className="fw-bold text-dark mb-2">{statusLost ? "Status Unavailable" : "Processing Failed"}</h3>
            {isEntra && <p className="text-muted mb-2">{stepsLabels[currentStep]}</p>}
            <p className="text-muted mb-5">{pendingError || errorMessage}</p>
            <Button
              type="primary"
              danger
              size="large"
              onClick={() => statusLost ? router.push("/history") : pendingCollection ? onPendingBack?.() : router.push(basePath)}
              style={{ borderRadius: "8px", padding: "0 30px" }}
            >
              {statusLost ? "Open Generation History" : generatorType === "final-config" ? "Back to Final Config" : "Return to Upload"}
            </Button>
          </div>
        )}

      </div>

      <style jsx global>{`
        /* Overriding some default Ant Design Stepper styles for larger appearance */
        .custom-stepper-wrapper .ant-steps-item-title {
          font-size: 16px !important;
          line-height: 28px !important;
          margin-left: 10px;
        }
        .custom-stepper-wrapper .ant-steps-item-tail {
           margin-left: 12px;
        }
        .animation-fade-in {
          animation: fadeIn 0.5s ease-in-out;
        }
        @keyframes fadeIn {
          from { opacity: 0; transform: translateY(10px); }
          to { opacity: 1; transform: translateY(0); }
        }
      `}</style>
    </div>
  );
}
