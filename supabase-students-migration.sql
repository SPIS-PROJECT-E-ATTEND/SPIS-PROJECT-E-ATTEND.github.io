-- Run this in Supabase Dashboard -> SQL Editor.
-- It updates the existing students table without deleting records.

ALTER TABLE public.students
  ADD COLUMN IF NOT EXISTS user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS lrn text,
  ADD COLUMN IF NOT EXISTS first_name text,
  ADD COLUMN IF NOT EXISTS middle_name text,
  ADD COLUMN IF NOT EXISTS last_name text,
  ADD COLUMN IF NOT EXISTS full_name text,
  ADD COLUMN IF NOT EXISTS grade text,
  ADD COLUMN IF NOT EXISTS section text,
  ADD COLUMN IF NOT EXISTS school_year text,
  ADD COLUMN IF NOT EXISTS status text,
  ADD COLUMN IF NOT EXISTS photo text,
  ADD COLUMN IF NOT EXISTS parent_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS parent_username text,
  ADD COLUMN IF NOT EXISTS qr_token uuid,
  ADD COLUMN IF NOT EXISTS created_at timestamptz NOT NULL DEFAULT now();

CREATE UNIQUE INDEX IF NOT EXISTS notifications_recipient_student_date_key
  ON public.notifications (
    recipient_user_id,
    student_lrn,
    attendance_date
  );

ALTER TABLE public.students
  ALTER COLUMN id SET DEFAULT gen_random_uuid();

UPDATE public.students
SET qr_token = gen_random_uuid()
WHERE qr_token IS NULL;

ALTER TABLE public.students
  ALTER COLUMN qr_token SET NOT NULL;

CREATE UNIQUE INDEX IF NOT EXISTS students_user_lrn_key
  ON public.students (user_id, lrn);

CREATE UNIQUE INDEX IF NOT EXISTS students_qr_token_key
  ON public.students (qr_token);

ALTER TABLE public.students ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Users can read their own students" ON public.students;
CREATE POLICY "Users can read their own students"
  ON public.students FOR SELECT
  TO authenticated
  USING ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can insert their own students" ON public.students;
CREATE POLICY "Users can insert their own students"
  ON public.students FOR INSERT
  TO authenticated
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can update their own students" ON public.students;
CREATE POLICY "Users can update their own students"
  ON public.students FOR UPDATE
  TO authenticated
  USING ((SELECT auth.uid()) = user_id)
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can delete their own students" ON public.students;
CREATE POLICY "Users can delete their own students"
  ON public.students FOR DELETE
  TO authenticated
  USING ((SELECT auth.uid()) = user_id);

-- Teachers and classes for Teachers & Classes module.
CREATE TABLE IF NOT EXISTS public.teachers (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  employee_id text NOT NULL,
  first_name text NOT NULL,
  middle_name text,
  last_name text NOT NULL,
  email text,
  status text NOT NULL DEFAULT 'Active',
  created_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.teachers
  DROP COLUMN IF EXISTS subject,
  ADD COLUMN IF NOT EXISTS user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS employee_id text,
  ADD COLUMN IF NOT EXISTS first_name text,
  ADD COLUMN IF NOT EXISTS middle_name text,
  ADD COLUMN IF NOT EXISTS last_name text,
  ADD COLUMN IF NOT EXISTS email text,
  ADD COLUMN IF NOT EXISTS status text DEFAULT 'Active',
  ADD COLUMN IF NOT EXISTS created_at timestamptz NOT NULL DEFAULT now();

-- Older versions allowed only one teacher per user. Remove that constraint
-- so the composite (user_id, employee_id) key can support multiple advisers.
ALTER TABLE public.teachers
  DROP CONSTRAINT IF EXISTS teachers_user_id_key;

ALTER TABLE public.teachers
  DROP CONSTRAINT IF EXISTS teachers_email_key;

-- Some older tables created this as a standalone unique index instead of a
-- constraint. Remove it too so it cannot reject additional advisers.
DROP INDEX IF EXISTS public.teachers_user_id_key;
DROP INDEX IF EXISTS public.teachers_email_key;

CREATE UNIQUE INDEX IF NOT EXISTS teachers_user_employee_key
  ON public.teachers (user_id, employee_id);

CREATE TABLE IF NOT EXISTS public.classes (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  grade text NOT NULL,
  section text NOT NULL,
  school_year text NOT NULL,
  adviser_id uuid REFERENCES public.teachers(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.classes
  DROP COLUMN IF EXISTS subject,
  ADD COLUMN IF NOT EXISTS user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS grade text,
  ADD COLUMN IF NOT EXISTS grade_level text,
  ADD COLUMN IF NOT EXISTS section text,
  ADD COLUMN IF NOT EXISTS section_name text,
  ADD COLUMN IF NOT EXISTS school_year text,
  ADD COLUMN IF NOT EXISTS adviser_id uuid REFERENCES public.teachers(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS substitute_teacher_id uuid REFERENCES public.teachers(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS created_at timestamptz NOT NULL DEFAULT now();

CREATE UNIQUE INDEX IF NOT EXISTS classes_user_grade_section_year_key
  ON public.classes (user_id, grade, section, school_year);

CREATE TABLE IF NOT EXISTS public.attendance (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  class_id uuid NOT NULL REFERENCES public.classes(id) ON DELETE CASCADE,
  student_lrn text NOT NULL,
  attendance_date date NOT NULL,
  school_year text NOT NULL,
  status text NOT NULL,
  remarks text,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.attendance
  ADD COLUMN IF NOT EXISTS user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS class_id uuid REFERENCES public.classes(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS student_lrn text,
  ADD COLUMN IF NOT EXISTS attendance_date date,
  ADD COLUMN IF NOT EXISTS school_year text,
  ADD COLUMN IF NOT EXISTS status text,
  ADD COLUMN IF NOT EXISTS remarks text,
  ADD COLUMN IF NOT EXISTS created_at timestamptz NOT NULL DEFAULT now(),
  ADD COLUMN IF NOT EXISTS updated_at timestamptz NOT NULL DEFAULT now();

ALTER TABLE public.attendance
  ALTER COLUMN id SET DEFAULT gen_random_uuid();

NOTIFY pgrst, 'reload schema';

CREATE UNIQUE INDEX IF NOT EXISTS attendance_user_class_student_date_key
  ON public.attendance (
    user_id,
    class_id,
    student_lrn,
    attendance_date
  );

CREATE TABLE IF NOT EXISTS public.notifications (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  recipient_user_id uuid NOT NULL REFERENCES auth.users(id) ON DELETE CASCADE,
  student_lrn text NOT NULL,
  attendance_date date NOT NULL,
  title text NOT NULL,
  message text NOT NULL,
  status text NOT NULL,
  read_at timestamptz,
  created_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.notifications
  ADD COLUMN IF NOT EXISTS user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS recipient_user_id uuid REFERENCES auth.users(id) ON DELETE CASCADE,
  ADD COLUMN IF NOT EXISTS student_lrn text,
  ADD COLUMN IF NOT EXISTS attendance_date date,
  ADD COLUMN IF NOT EXISTS title text,
  ADD COLUMN IF NOT EXISTS message text,
  ADD COLUMN IF NOT EXISTS status text,
  ADD COLUMN IF NOT EXISTS read_at timestamptz,
  ADD COLUMN IF NOT EXISTS created_at timestamptz NOT NULL DEFAULT now();

ALTER TABLE public.notifications ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Users can read their own notifications" ON public.notifications;
CREATE POLICY "Users can read their own notifications"
  ON public.notifications FOR SELECT TO authenticated
  USING ((SELECT auth.uid()) = recipient_user_id);

DROP POLICY IF EXISTS "Admins can insert notifications" ON public.notifications;
CREATE POLICY "Admins can insert notifications"
  ON public.notifications FOR INSERT TO authenticated
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Parents can update their notifications" ON public.notifications;
CREATE POLICY "Parents can update their notifications"
  ON public.notifications FOR UPDATE TO authenticated
  USING ((SELECT auth.uid()) = recipient_user_id)
  WITH CHECK ((SELECT auth.uid()) = recipient_user_id);

DROP POLICY IF EXISTS "Parents can read linked students" ON public.students;
CREATE POLICY "Parents can read linked students"
  ON public.students FOR SELECT TO authenticated
  USING ((SELECT auth.uid()) = parent_user_id);

DROP FUNCTION IF EXISTS public.record_qr_attendance(
  uuid,
  text,
  date,
  text,
  text,
  text
);

CREATE OR REPLACE FUNCTION public.record_qr_attendance(
  p_class_id uuid,
  p_student_lrn text,
  p_attendance_date date,
  p_school_year text,
  p_status text,
  p_remarks text,
  p_qr_token uuid
)
RETURNS void
LANGUAGE plpgsql
SECURITY INVOKER
SET search_path = public
AS $$
BEGIN
  IF auth.uid() IS NULL THEN
    RAISE EXCEPTION 'Authentication required';
  END IF;

  IF NOT EXISTS (
    SELECT 1
    FROM public.students
    WHERE user_id = auth.uid()
      AND lrn = p_student_lrn
      AND qr_token = p_qr_token
  ) THEN
    RAISE EXCEPTION 'Invalid or unregistered QR token';
  END IF;

  INSERT INTO public.notifications (
    user_id,
    recipient_user_id,
    student_lrn,
    attendance_date,
    title,
    message,
    status
  )
  SELECT
    auth.uid(),
    parent_user_id,
    p_student_lrn,
    p_attendance_date,
    'Attendance Recorded',
    'Your child was marked Present after a QR scan.',
    p_status
  FROM public.students
  WHERE user_id = auth.uid()
    AND lrn = p_student_lrn
    AND parent_user_id IS NOT NULL
  ON CONFLICT DO NOTHING;

  INSERT INTO public.attendance (
    user_id,
    class_id,
    student_lrn,
    attendance_date,
    school_year,
    status,
    remarks,
    updated_at
  )
  VALUES (
    auth.uid(),
    p_class_id,
    p_student_lrn,
    p_attendance_date,
    p_school_year,
    p_status,
    p_remarks,
    now()
  )
  ON CONFLICT (
    user_id,
    class_id,
    student_lrn,
    attendance_date
  )
  DO UPDATE SET
    status = EXCLUDED.status,
    remarks = EXCLUDED.remarks,
    updated_at = now();
END;
$$;

GRANT EXECUTE ON FUNCTION public.record_qr_attendance(
  uuid,
  text,
  date,
  text,
  text,
  text,
  uuid
) TO authenticated;

ALTER TABLE public.attendance ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Users can read their own attendance" ON public.attendance;
CREATE POLICY "Users can read their own attendance"
  ON public.attendance FOR SELECT TO authenticated
  USING ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can insert their own attendance" ON public.attendance;
CREATE POLICY "Users can insert their own attendance"
  ON public.attendance FOR INSERT TO authenticated
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can update their own attendance" ON public.attendance;
CREATE POLICY "Users can update their own attendance"
  ON public.attendance FOR UPDATE TO authenticated
  USING ((SELECT auth.uid()) = user_id)
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can delete their own attendance" ON public.attendance;
CREATE POLICY "Users can delete their own attendance"
  ON public.attendance FOR DELETE TO authenticated
  USING ((SELECT auth.uid()) = user_id);

-- Older class schemas used a required school_year_id column. The app stores
-- the school year as text in school_year, so make the legacy column optional.
DO $$
BEGIN
  IF EXISTS (
    SELECT 1
    FROM information_schema.columns
    WHERE table_schema = 'public'
      AND table_name = 'classes'
      AND column_name = 'school_year_id'
  ) THEN
    EXECUTE 'ALTER TABLE public.classes ALTER COLUMN school_year_id DROP NOT NULL';
  END IF;
END
$$;

NOTIFY pgrst, 'reload schema';

ALTER TABLE public.teachers ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.classes ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Users can read their own teachers" ON public.teachers;
CREATE POLICY "Users can read their own teachers"
  ON public.teachers FOR SELECT TO authenticated
  USING ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can insert their own teachers" ON public.teachers;
CREATE POLICY "Users can insert their own teachers"
  ON public.teachers FOR INSERT TO authenticated
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can update their own teachers" ON public.teachers;
CREATE POLICY "Users can update their own teachers"
  ON public.teachers FOR UPDATE TO authenticated
  USING ((SELECT auth.uid()) = user_id)
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can delete their own teachers" ON public.teachers;
CREATE POLICY "Users can delete their own teachers"
  ON public.teachers FOR DELETE TO authenticated
  USING ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can read their own classes" ON public.classes;
CREATE POLICY "Users can read their own classes"
  ON public.classes FOR SELECT TO authenticated
  USING ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can insert their own classes" ON public.classes;
CREATE POLICY "Users can insert their own classes"
  ON public.classes FOR INSERT TO authenticated
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can update their own classes" ON public.classes;
CREATE POLICY "Users can update their own classes"
  ON public.classes FOR UPDATE TO authenticated
  USING ((SELECT auth.uid()) = user_id)
  WITH CHECK ((SELECT auth.uid()) = user_id);

DROP POLICY IF EXISTS "Users can delete their own classes" ON public.classes;
CREATE POLICY "Users can delete their own classes"
  ON public.classes FOR DELETE TO authenticated
  USING ((SELECT auth.uid()) = user_id);
