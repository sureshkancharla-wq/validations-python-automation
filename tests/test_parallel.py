import os
import unittest

from app.services.parallel import parallel_map


def square(n):
    return n * n


def crash_in_worker(task):
    parent, n = task
    if os.getpid() != parent and n == 2:
        os._exit(1)  # as when the system kills a worker for lack of memory
    return n


def fail(n):
    raise ValueError(f"bad {n}")


class ParallelMapTests(unittest.TestCase):
    def test_order_is_kept(self):
        self.assertEqual(list(parallel_map(square, range(12), 3)), [n * n for n in range(12)])

    def test_work_continues_when_a_worker_dies(self):
        items = [(os.getpid(), n) for n in range(6)]
        with self.assertLogs("app.services.parallel", "WARNING"):
            self.assertEqual(list(parallel_map(crash_in_worker, items, 2)), list(range(6)))

    def test_errors_of_the_function_are_raised(self):
        with self.assertRaisesRegex(ValueError, "bad 0"):
            list(parallel_map(fail, range(3), 2))


if __name__ == "__main__":
    unittest.main()
