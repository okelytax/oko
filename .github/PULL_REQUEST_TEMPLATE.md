## Summary

- What changed and why:

## Verification

- [ ] `pwsh -NoProfile -File .\scripts\build.ps1 -Configuration Release` succeeded
- [ ] `pwsh -NoProfile -File .\scripts\test.ps1 -Configuration Release -Integration` passed
- [ ] `.\dist\OKOSetup.exe --validate` passed
- [ ] `pwsh -NoProfile -File .\scripts\validate.ps1` reported 0 findings

## Security and Architecture Checklist

- [ ] Zero new external dependencies or network calls
- [ ] Any new `.cs` files are explicitly listed in their `.csproj`
- [ ] Local file paths go through `LocalPathGuard`
- [ ] No personal paths or build outputs (`dist/`, `bin/`, `obj/`) committed
