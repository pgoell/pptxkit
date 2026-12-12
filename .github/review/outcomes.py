"""How the CI review's findings were answered, for pull requests merged lately.

Usage: python3 .github/review/outcomes.py [days] [sample size]
"""

import json
import random
import re
import subprocess
import sys
from collections import Counter
from datetime import UTC, datetime, timedelta

BOT = "github-actions"
DAYS = 7
SAMPLE = 5
ANSWERS = ("fixed", "rejected", "intentional", "didn't matter")

QUERY = """
query($owner: String!, $name: String!, $n: Int!) {
  repository(owner: $owner, name: $name) {
    pullRequest(number: $n) {
      reviewThreads(first: 100) { pageInfo { hasNextPage } nodes { comments(first: 20) {
        pageInfo { hasNextPage } nodes { author { login } body } } } }
      comments(first: 100) { pageInfo { hasNextPage } nodes { author { login } body } }
    }
  }
}
"""


def gh(*args: str) -> str:
    run = subprocess.run(["gh", *args], check=True, capture_output=True, text=True)
    return run.stdout


def by_bot(comment: dict) -> bool:
    return (comment["author"] or {}).get("login") == BOT


def cut_off(node: dict) -> bool:
    threads = node["reviewThreads"]
    lists = [threads, node["comments"], *(t["comments"] for t in threads["nodes"])]
    return any(each["pageInfo"]["hasNextPage"] for each in lists)


def answer(replies: list[dict]) -> str:
    for reply in replies:
        if not by_bot(reply):
            first = reply["body"].strip().lower()
            return next((a for a in ANSWERS if first.startswith(a)), "other")
    return "unanswered"


def main() -> None:
    given = [int(a) for a in sys.argv[1:3]]
    days, size = given + [DAYS, SAMPLE][len(given) :]
    since = (datetime.now(UTC) - timedelta(days=days)).date().isoformat()
    repo = gh("repo", "view", "--json", "nameWithOwner", "--jq", ".nameWithOwner").strip()
    prs = json.loads(
        gh(
            "pr",
            "list",
            "-R",
            repo,
            "--state",
            "merged",
            "--limit",
            "500",
            "--search",
            f"merged:>={since}",
            "--json",
            "number",
        )
    )
    answers: Counter[str] = Counter()
    rounds: Counter[int] = Counter()
    with_design = []
    incomplete = []
    for pr in prs:
        owner, name = repo.split("/")
        data = json.loads(
            gh(
                "api",
                "graphql",
                "-f",
                f"query={QUERY}",
                "-F",
                f"owner={owner}",
                "-F",
                f"name={name}",
                "-F",
                f"n={pr['number']}",
            )
        )
        node = data["data"]["repository"]["pullRequest"]
        if cut_off(node):
            incomplete.append(pr["number"])
        for thread in node["reviewThreads"]["nodes"]:
            first, *replies = thread["comments"]["nodes"]
            important = first["body"].lstrip("* ").startswith("Important")
            if by_bot(first) and important:
                answers[answer(replies)] += 1
        bodies = [c["body"] for c in node["comments"]["nodes"] if by_bot(c)]
        marker = r"ci-review:review sha=\w+ round=(\d+)"
        marks = [int(m) for b in bodies for m in re.findall(marker, b)]
        if marks:
            rounds[max(marks)] += 1
        design = r"^- \*\*Design\*\*"
        if any(b.startswith("**Review**") and re.search(design, b, re.M) for b in bodies):
            with_design.append(pr["number"])

    print(f"{len(prs)} pull requests merged since {since}")
    print("Important threads by answer:", dict(answers) or "none")
    print("Pull requests by rounds:", dict(sorted(rounds.items())) or "none")
    if incomplete:
        print("Counted only in part, too many comments for one page:", incomplete)
    pick = random.sample(with_design, min(size, len(with_design)))
    print(f"Read the Design points of {len(pick)} of {len(with_design)}:")
    for n in pick:
        print(f"  https://github.com/{repo}/pull/{n}")


if __name__ == "__main__":
    main()
