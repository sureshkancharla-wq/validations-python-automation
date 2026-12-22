import os
import unittest

from app.services.parallel import parallel_map, shared_pool, worker_count


def square(n):
    return n * n


def crash_in_worker(task):
    parent, n = task
    if os.getpid() != parent and n == 2:
        os._exit(1)  # as when the system kills a worker for lack of memory
    return n


def fail(n):
    raise ValueError(f"bad {n}")


def worker_pid(_):
    return os.getpid()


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

    def test_shared_pool_is_reused_and_kept_open(self):
        with shared_pool(2) as pool:
            first = set(parallel_map(worker_pid, range(8), 2, pool))
            self.assertEqual(list(parallel_map(square, range(5), 2, pool)), [0, 1, 4, 9, 16])
            second = set(parallel_map(worker_pid, range(8), 2, pool))
            self.assertNotIn(os.getpid(), first | second)
            self.assertLessEqual(len(first | second), 2)   # the same two processes served every call

    def test_no_workers_runs_here(self):
        with shared_pool(1) as pool:
            self.assertIsNone(pool)
            self.assertEqual(set(parallel_map(worker_pid, range(3), 1, pool)), {os.getpid()})

    def test_shared_pool_that_broke_falls_back_for_later_calls(self):
        items = [(os.getpid(), n) for n in range(6)]
        with shared_pool(2) as pool, self.assertLogs("app.services.parallel", "WARNING"):
            self.assertEqual(list(parallel_map(crash_in_worker, items, 2, pool)), list(range(6)))
            self.assertEqual(list(parallel_map(square, range(4), 2, pool)), [0, 1, 4, 9])

    def test_threshold_can_be_lowered(self):
        os.environ.pop("DATA_WORKERS", None)
        self.assertEqual(worker_count(300_000), 1)
        self.assertGreaterEqual(worker_count(300_000, min_cells=100_000), 1)


if __name__ == "__main__":
    unittest.main()
