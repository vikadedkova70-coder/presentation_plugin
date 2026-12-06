/** Сценарий предпросмотра из ?scenario=. По умолчанию — «admin». */
export function runtimeScenario(): string {
  const params = new URLSearchParams(window.location.search);
  return params.get("scenario") || "admin";
}
