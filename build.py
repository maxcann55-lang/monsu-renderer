"""One-command pipeline: generate -> render -> clean -> verify.

    python build.py            generate variables, render statements,
                               drop stale bank outputs, verify everything
    python build.py --pages    additionally convert to PDF and check page
                               counts (ABSA 4, Capitec 28, FNB 2, Nedbank 6)
    python build.py --no-generate   skip regeneration (use existing populated
                               Variables files)

All paths honour MONSU_ROOT / MONSU_DATA / MONSU_OUT (see verify_outputs.py),
so the whole pipeline can run against an alternate Data folder, e.g. for
testing dynamic input data.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

BANKS = (
    'FNB', 'Capitec', 'Nedbank', 'ABSA', 'GoTyme', 'StandardBank',
    'Mukuru', 'ABSA Statement', 'Capitec POP', 'Capitec Instant',
    'Nedbank POA', 'Sicknote', 'Payslip', 'Matric Certificate',
    'SARS Tax Number',
  )


def main(argv):
    pages = '--pages' in argv
    if '--no-generate' not in argv:
        import generate_transactions as gen
        if gen.main():
            return 1

    import render_statements as rs
    written = rs.main()
    keep = {os.path.basename(p) for p in written}

    # drop bank outputs no longer backed by a Data row (stale orphans)
    if os.path.isdir(rs.OUT):
        for f in sorted(os.listdir(rs.OUT)):
            if f.endswith('.ods') and f.split(' - ')[0] in BANKS \
                    and f not in keep:
                os.remove(os.path.join(rs.OUT, f))
                print(f'removed stale output: {f}')

    import verify_outputs as vo
    return vo.verify(pages=pages)


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
