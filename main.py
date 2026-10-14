if __name__ == "__main__":
    import sys
    if "--self-test" in sys.argv:
        from pathlib import Path
        from wordstudio.diagnostics import self_test
        index = sys.argv.index("--self-test")
        raise SystemExit(self_test(Path(sys.argv[index + 1]), "--with-word" in sys.argv))
    from wordstudio.app import main
    main()
