"""Pruebas mínimas del núcleo matemático y de clasificación."""
from app import build_paper_profile, diagnostic_metrics, intervention_metrics

paper = """
Randomized double-blind placebo-controlled trial
Abstract
Objective: To assess treatment X in adults with hypertension.
Methods: Participants were randomized with a computer-generated sequence and allocation concealment.
Results: The primary outcome was mortality. Events occurred in 10/100 versus 20/100,
RR 0.50, 95% CI 0.25-0.98. Intention-to-treat analysis was used. Lost to follow-up was 3%.
Introduction
"""

profile = build_paper_profile(paper, "prueba.pdf")
assert profile.design == "Ensayo clínico aleatorizado"

intervention = intervention_metrics(10, 100, 20, 100)
assert round(intervention["RR"], 3) == 0.5
assert round(intervention["NNT"], 3) == 10.0

diagnostic = diagnostic_metrics(80, 20, 10, 90, 0.30)
assert round(diagnostic["LR+"], 3) == 4.889
assert round(diagnostic["LR-"], 3) == 0.136

print("Smoke test correcto")
