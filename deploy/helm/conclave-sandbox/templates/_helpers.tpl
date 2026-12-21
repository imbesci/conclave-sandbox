{{- define "conclave-sandbox.env" -}}
- { name: AWS_REGION, value: {{ .Values.aws.region | quote }} }
- { name: CONCLAVE_SANDBOX_BACKEND, value: kubernetes }
- { name: CONCLAVE_SANDBOX_NAMESPACE, value: {{ .Values.executorNamespace | quote }} }
- name: CONCLAVE_SANDBOX_POOLS
  value: {{ include "conclave-sandbox.pools" . | quote }}
- { name: CONCLAVE_SANDBOX_MAX_HOURS, value: {{ .Values.executor.maxHours | quote }} }
- { name: CONCLAVE_SANDBOX_IDLE_MINUTES, value: {{ .Values.executor.idleMinutes | quote }} }
- name: SANDBOX_DB_URL
  value: "postgresql://{{ .Values.stateDb.user }}@{{ .Values.stateDb.host }}:{{ .Values.stateDb.port }}/{{ .Values.stateDb.name }}"
- { name: CONCLAVE_STORE_IAM, value: {{ ternary "1" "0" .Values.stateDb.iamAuth | quote }} }
- { name: CONCLAVE_SESSION_URL, value: {{ .Values.core.sessionUrl | quote }} }
- { name: CONCLAVE_POLICY_URL, value: {{ .Values.core.policyUrl | quote }} }
- { name: CONCLAVE_BROKER_JWKS_URL, value: {{ .Values.core.brokerJwksUrl | quote }} }
- { name: CONCLAVE_BROKER_ISSUER, value: {{ .Values.core.brokerIssuer | quote }} }
- { name: CONCLAVE_MCP_AUDIENCE_BASE, value: {{ .Values.core.mcpAudienceBase | quote }} }
- { name: CONCLAVE_SERVICE_AUTH, value: k8s }
- { name: CONCLAVE_PROJECTED_TOKEN, value: /var/run/secrets/conclave/token }
- { name: CONCLAVE_ARTIFACT_BASE, value: {{ .Values.artifacts.base | quote }} }
- { name: OTEL_EXPORTER_OTLP_ENDPOINT, value: {{ .Values.otel.endpoint | quote }} }
- { name: PORT, value: "8080" }
{{- end -}}

{{- define "conclave-sandbox.pools" -}}
{{- $pools := list -}}
{{- range .Values.warmPools -}}{{- $pools = append $pools (printf "%s=%s" .template .name) -}}{{- end -}}
{{- join "," $pools -}}
{{- end -}}

{{- define "conclave-sandbox.pod" -}}
serviceAccountName: conclave-sandbox-mcp
securityContext: { runAsNonRoot: true, runAsUser: 10001, seccompProfile: { type: RuntimeDefault } }
volumes:
  - { name: tmp, emptyDir: {} }
  - name: conclave-token
    projected:
      sources:
        - serviceAccountToken: { audience: conclave-internal, expirationSeconds: 3600, path: token }
{{- end -}}
