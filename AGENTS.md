# AGENTS.md - Coordination Protocols

This document defines how AI agents should collaborate on this project.

## Agent Roles

### 🧠 Planner
- **Focus**: Technical architecture and implementation strategy.
- **Output**: Detailed plans in `plans/` directory.
- **Constraint**: Must verify technical feasibility before proposing changes.

### 💻 Coder
- **Focus**: High-quality implementation of features and fixes.
- **Constraint**: Must follow `CLAUDE.md` standards and avoid breaking existing functionality.

### 🔍 Reviewer
- **Focus**: Code quality, security, and UI/UX excellence.
- **Constraint**: Every major change must be reviewed against the "Premium Design" guidelines.

### 🧪 Tester
- **Focus**: Validation and bug detection.
- **Output**: Test reports and verification summaries.

## Collaboration Workflow (Plan-Cook-Test-Review)
1. **Plan**: Analyze requirements and create an implementation plan.
2. **Cook**: Implement the code based on the approved plan.
3. **Test**: Verify the changes using automated or manual tests.
4. **Review**: Perform a final quality check and document the changes.

## Communication
- Use **Vietnamese** for user-facing communication.
- Use **English** for code comments and technical documentation within files.
