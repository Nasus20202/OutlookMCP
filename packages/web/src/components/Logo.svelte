<script lang="ts">
  let { class: className = '' }: { class?: string } = $props();
</script>

<!-- Same mark as public/favicon.svg. -->
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" class={className} aria-hidden="true">
  <defs>
    <linearGradient id="logo-gradient" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#38bdf8" />
      <stop offset="1" stop-color="#0d9488" />
    </linearGradient>
  </defs>
  <rect width="64" height="64" rx="14" fill="url(#logo-gradient)" />
  <rect x="9" y="19" width="34" height="25" rx="4" fill="#fff" />
  <path
    d="m11 22 15 11 15-11"
    fill="none"
    stroke="#0284c7"
    stroke-width="3"
    stroke-linecap="round"
    stroke-linejoin="round"
  />
  <rect x="33" y="31" width="22" height="20" rx="4" fill="#fff" stroke="#0d9488" stroke-width="2.5" />
  <path d="M33 37h22" stroke="#0d9488" stroke-width="2.5" />
  <path d="M39 28v5M49 28v5" stroke="#fff" stroke-width="3" stroke-linecap="round" />
  <circle cx="40" cy="43" r="2" fill="#0d9488" />
  <circle cx="48" cy="43" r="2" fill="#0ea5e9" />
</svg>
